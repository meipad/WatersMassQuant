"""
Sequence list parser and RAW folder matcher.

Supports:
1. Waters MassLynx native .SPL files (Jet 4.0 / Access .mdb format, zero ODBC driver required)
2. Excel sequence tables (.xlsx / .xlsm)
3. Delimited text sequence tables (.csv / .tsv / .txt)
4. Auto-generated sequence list directly from a folder of .raw directories (_HEADER.TXT)
"""
from __future__ import annotations

import csv
import datetime
import os
import re
import struct
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Tuple

import openpyxl

from core.waters_raw import parse_header_txt


@dataclass
class SequenceRow:
    """One row of the sample sequence matched (or unmatched) to a Waters .raw folder."""
    row_index: int                     # 1-based display/sequence order
    fields: Dict[str, Any]             # Original sequence columns preserved verbatim
    raw_name: str = ""                 # Matched .raw folder stem (without .raw)
    raw_path: Optional[str] = None     # Absolute path to .raw folder, or None if unmatched
    match_status: str = "未匹配"        # "已匹配", "未找到RAW", "目录补充RAW"
    sample_label: str = ""             # Friendly sample name for display


@dataclass
class SequenceTable:
    """Loaded sequence table with ordered columns and rows."""
    source_path: str
    columns: List[str]
    file_name_col: str
    sample_name_col: str
    rows: List[SequenceRow] = field(default_factory=list)


# ---------------------------------------------------------------------------
# Pure-Python Jet 4.0 (.SPL / .mdb) parser
# ---------------------------------------------------------------------------

_JET4_PAGE_SIZE = 4096
_JET3_PAGE_SIZE = 2048


def _decode_jet4_value(raw_v: bytes, ctype: int) -> Any:
    if not raw_v:
        return ""
    if ctype == 1:  # Boolean
        return bool(raw_v[0])
    if ctype == 2:  # Byte
        return raw_v[0]
    if ctype == 3 and len(raw_v) >= 2:  # Int16
        return struct.unpack_from("<h", raw_v, 0)[0]
    if ctype == 4 and len(raw_v) >= 4:  # Int32
        return struct.unpack_from("<i", raw_v, 0)[0]
    if ctype == 6 and len(raw_v) >= 4:  # Float32
        v = struct.unpack_from("<f", raw_v, 0)[0]
        return _clean_float(v)
    if ctype == 7 and len(raw_v) >= 8:  # Float64
        v = struct.unpack_from("<d", raw_v, 0)[0]
        return _clean_float(v)
    if ctype == 8 and len(raw_v) >= 8:  # DateTime (days since 1899-12-30)
        days = struct.unpack_from("<d", raw_v, 0)[0]
        try:
            dt = datetime.datetime(1899, 12, 30) + datetime.timedelta(days=days)
            return dt.strftime("%Y-%m-%d %H:%M:%S")
        except Exception:
            return days
    if ctype in (10, 12):  # Text / Memo
        if len(raw_v) >= 2 and raw_v[0] == 0xFF and raw_v[1] == 0xFE:
            # Jet4 compressed Unicode
            return raw_v[2:].decode("latin1", errors="replace").strip("\x00")
        return raw_v.decode("utf-16le", errors="replace").strip("\x00")
    return raw_v.decode("latin1", errors="ignore").strip("\x00")


def _clean_float(v: float) -> Any:
    if not (v == v):  # NaN
        return ""
    r = round(v, 6)
    if abs(r - round(r)) < 1e-6:
        return int(round(r))
    return r


def _assemble_tdef_bytes(data: bytes, start_page: int, page_size: int) -> bytes:
    """Concatenate multi-page Jet TDEF definition if it spans multiple pages."""
    buf = bytearray()
    pg = start_page
    seen = set()
    first = True
    while pg and pg not in seen and pg * page_size + page_size <= len(data):
        seen.add(pg)
        page = data[pg * page_size : (pg + 1) * page_size]
        next_pg = struct.unpack_from("<I", page, 4)[0]
        if first:
            buf.extend(page)
            first = False
        else:
            # Continuation TDEF pages start payload at offset 8
            buf.extend(page[8:])
        pg = next_pg
    return bytes(buf)


def _parse_jet4_tdef(data: bytes, tdef_page: int) -> Tuple[List[Dict[str, Any]], int]:
    """Parse a Jet 4.0 Table Definition page -> (columns, num_rows)."""
    buf = _assemble_tdef_bytes(data, tdef_page, _JET4_PAGE_SIZE)
    num_rows = struct.unpack_from("<I", buf, 0x10)[0]
    num_cols = struct.unpack_from("<H", buf, 0x2D)[0]
    num_real_idx = struct.unpack_from("<I", buf, 0x33)[0]

    pos = 0x3F + num_real_idx * 12
    cols: List[Dict[str, Any]] = []
    for _ in range(num_cols):
        if pos + 25 > len(buf):
            break
        ctype = buf[pos]
        col_id = struct.unpack_from("<H", buf, pos + 5)[0]
        var_num = struct.unpack_from("<H", buf, pos + 7)[0]
        col_num = struct.unpack_from("<H", buf, pos + 9)[0]
        flags = buf[pos + 15]
        fixed_off = struct.unpack_from("<H", buf, pos + 21)[0]
        col_len = struct.unpack_from("<H", buf, pos + 23)[0]
        cols.append({
            "type": ctype,
            "id": col_id,
            "var_num": var_num,
            "col_num": col_num,
            "fixed": bool(flags & 0x01),
            "fixed_off": fixed_off,
            "len": col_len,
            "name": "",
        })
        pos += 25

    for c in cols:
        if pos + 2 > len(buf):
            break
        nlen = struct.unpack_from("<H", buf, pos)[0]
        pos += 2
        c["name"] = buf[pos : pos + nlen].decode("utf-16le", errors="replace")
        pos += nlen

    # Keep columns in logical display order (by col_id)
    cols.sort(key=lambda x: x["id"])
    return cols, num_rows


def _parse_jet4_rows(data: bytes, tdef_page: int, cols: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Read all active data records belonging to tdef_page in a Jet 4.0 file."""
    n_pages = len(data) // _JET4_PAGE_SIZE
    rows: List[Dict[str, Any]] = []

    for pg in range(n_pages):
        p = data[pg * _JET4_PAGE_SIZE : (pg + 1) * _JET4_PAGE_SIZE]
        if p[0] != 0x01 or p[1] != 0x01:
            continue
        owner = struct.unpack_from("<I", p, 4)[0]
        if owner != tdef_page:
            continue

        n_rec = struct.unpack_from("<H", p, 12)[0]
        for r in range(n_rec):
            off = struct.unpack_from("<H", p, 14 + r * 2)[0]
            if off & 0x8000:
                continue  # deleted record
            if off & 0x4000:
                continue  # overflow/lookup pointer
            rec_start = off & 0x0FFF
            if r == 0:
                rec_end = _JET4_PAGE_SIZE
            else:
                prev_off = struct.unpack_from("<H", p, 14 + (r - 1) * 2)[0]
                rec_end = prev_off & 0x0FFF
            if rec_end <= rec_start or rec_start + 4 > _JET4_PAGE_SIZE:
                continue

            rec = p[rec_start:rec_end]
            row_ncols = struct.unpack_from("<H", rec, 0)[0]
            null_len = (row_ncols + 7) // 8
            if len(rec) < 2 + null_len:
                continue
            null_bitmap = rec[len(rec) - null_len :]

            # Variable-length column offset table sits immediately before null_bitmap
            var_count = 0
            var_offsets: List[int] = []
            has_var = any(not c["fixed"] for c in cols)
            if has_var and len(rec) >= 2 + null_len + 2:
                var_pos = len(rec) - null_len - 2
                var_count = struct.unpack_from("<H", rec, var_pos)[0]
                # Guard against corrupt/unexpected counts
                if var_count <= len(cols) + 64 and var_pos >= 2 * (var_count + 1):
                    for vi in range(var_count + 1):
                        vo = struct.unpack_from("<H", rec, var_pos - 2 * (vi + 1))[0]
                        var_offsets.append(vo)
                else:
                    var_count = 0

            row_dict: Dict[str, Any] = {}
            for c in cols:
                ci = c["id"]
                is_present = bool(null_bitmap[ci // 8] & (1 << (ci % 8))) if ci < row_ncols else False
                if not is_present:
                    row_dict[c["name"]] = ""
                    continue
                if c["fixed"]:
                    s0 = 2 + c["fixed_off"]
                    s1 = s0 + c["len"]
                    raw_v = rec[s0:s1] if s1 <= len(rec) else b""
                    row_dict[c["name"]] = _decode_jet4_value(raw_v, c["type"])
                else:
                    vn = c["var_num"]
                    if vn < var_count and vn + 1 < len(var_offsets):
                        s0, s1 = var_offsets[vn], var_offsets[vn + 1]
                        if 0 <= s0 <= s1 <= len(rec):
                            raw_v = rec[s0:s1]
                            row_dict[c["name"]] = _decode_jet4_value(raw_v, c["type"])
                        else:
                            row_dict[c["name"]] = ""
                    else:
                        row_dict[c["name"]] = ""
            rows.append(row_dict)
    return rows


def _find_analysis_tdef_page_jet4(data: bytes) -> Optional[int]:
    """Locate the TDEF page for the MassLynx ANALYSIS table (or any table containing FILE_NAME)."""
    n_pages = len(data) // _JET4_PAGE_SIZE
    # Strategy 1: Scan all TDEF pages (type 0x02, subtype 0x01) for FILE_NAME column
    candidates: List[Tuple[int, int]] = []
    for pg in range(1, n_pages):
        p = data[pg * _JET4_PAGE_SIZE : (pg + 1) * _JET4_PAGE_SIZE]
        if p[0] == 0x02 and p[1] == 0x01:
            try:
                cols, nrows = _parse_jet4_tdef(data, pg)
            except Exception:
                continue
            col_names = {c["name"].upper() for c in cols}
            if "FILE_NAME" in col_names:
                return pg
            if "FILE_TEXT" in col_names or "SAMPLE_LOCATION" in col_names:
                candidates.append((pg, nrows))
    if candidates:
        candidates.sort(key=lambda x: x[1], reverse=True)
        return candidates[0][0]
    return None


def parse_masslynx_spl(spl_path: str) -> SequenceTable:
    """Parse a Waters MassLynx .SPL file (Jet 4.0 binary or tab/comma-delimited text)."""
    with open(spl_path, "rb") as f:
        data = f.read()

    # Check if Jet DB (Standard Jet DB at offset 4)
    if len(data) >= 32 and b"Standard Jet DB" in data[:32]:
        version_byte = data[0x14]
        if version_byte != 0x01:
            raise ValueError(f"暂不支持该 Jet 版本 ({version_byte})，请在 MassLynx 中另存为 CSV/Excel 序列表后导入。")

        tdef_page = _find_analysis_tdef_page_jet4(data)
        if tdef_page is None:
            raise ValueError("未在 .SPL 文件中找到 ANALYSIS 序列表结构。")

        cols, _ = _parse_jet4_tdef(data, tdef_page)
        raw_rows = _parse_jet4_rows(data, tdef_page, cols)

        # Sort by Index if present
        if any("Index" in r and isinstance(r.get("Index"), (int, float)) for r in raw_rows):
            raw_rows.sort(key=lambda r: float(r["Index"]) if isinstance(r.get("Index"), (int, float)) else 1e9)

        # Determine non-empty rows (skip blank header/trailing placeholder rows)
        valid_rows: List[Dict[str, Any]] = []
        for r in raw_rows:
            fn = str(r.get("FILE_NAME", "")).strip()
            ft = str(r.get("FILE_TEXT", "")).strip()
            loc = str(r.get("SAMPLE_LOCATION", "")).strip()
            if fn or ft or loc:
                valid_rows.append(r)

        # Filter out internal VERSION column and completely empty columns
        preferred_order = [
            "Index", "FILE_NAME", "FILE_TEXT", "SAMPLE_LOCATION", "INJ_VOL",
            "TYPE", "CONC_A", "CONC_B", "CONC_C", "MS_FILE", "MS_TUNE_FILE", "INLET_FILE",
        ]
        all_col_names = [c["name"] for c in cols if c["name"].upper() != "VERSION"]
        non_empty_cols = [
            cn for cn in all_col_names
            if any(str(r.get(cn, "")).strip() != "" for r in valid_rows)
        ]
        if not non_empty_cols:
            non_empty_cols = all_col_names

        # Order columns cleanly: Index/SPL行号 first, then FILE_NAME, FILE_TEXT, ...
        ordered_cols = [c for c in preferred_order if c in non_empty_cols]
        ordered_cols += [c for c in non_empty_cols if c not in ordered_cols]

        # Rename Index -> SPL行号 for clarity, or keep original headers with friendly display
        seq_rows: List[SequenceRow] = []
        for idx, r in enumerate(valid_rows, start=1):
            fields = {cn: r.get(cn, "") for cn in ordered_cols}
            fn_val = str(fields.get("FILE_NAME", "")).strip()
            ft_val = str(fields.get("FILE_TEXT", "")).strip()
            seq_rows.append(SequenceRow(
                row_index=idx,
                fields=fields,
                sample_label=ft_val or fn_val or f"Row_{idx}",
            ))

        fn_col = "FILE_NAME" if "FILE_NAME" in ordered_cols else ordered_cols[0]
        sn_col = "FILE_TEXT" if "FILE_TEXT" in ordered_cols else fn_col
        return SequenceTable(
            source_path=spl_path,
            columns=ordered_cols,
            file_name_col=fn_col,
            sample_name_col=sn_col,
            rows=seq_rows,
        )

    # Fallback: text-based .SPL (tab-delimited export)
    return parse_text_sequence(spl_path)


# ---------------------------------------------------------------------------
# Excel (.xlsx) and CSV/TSV sequence parsers
# ---------------------------------------------------------------------------

def _guess_key_columns(columns: List[str]) -> Tuple[str, str]:
    """Guess (file_name_col, sample_name_col) from column header names."""
    fn_candidates = [
        "file_name", "filename", "file name", "raw", "raw文件", "raw文件名",
        "数据文件", "文件名", "datafile", "data_file", "acquired name",
    ]
    sn_candidates = [
        "file_text", "sample_name", "samplename", "sample name", "sample",
        "样品名", "样品名称", "样品", "sample description", "description", "名称",
    ]

    fn_col = ""
    sn_col = ""
    lower_map = {c.strip().lower(): c for c in columns}
    for k in fn_candidates:
        if k in lower_map:
            fn_col = lower_map[k]
            break
    if not fn_col:
        for c in columns:
            cl = c.lower()
            if "raw" in cl or "file_name" in cl or "文件名" in cl:
                fn_col = c
                break

    for k in sn_candidates:
        if k in lower_map:
            sn_col = lower_map[k]
            break
    if not sn_col:
        for c in columns:
            cl = c.lower()
            if "样品" in cl or "sample" in cl or "name" in cl:
                sn_col = c
                break

    if not fn_col and columns:
        fn_col = columns[0]
    if not sn_col:
        sn_col = columns[1] if len(columns) > 1 else fn_col
    return fn_col, sn_col


def parse_excel_sequence(xlsx_path: str, sheet_name: Optional[str] = None) -> SequenceTable:
    wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
    ws = wb[sheet_name] if (sheet_name and sheet_name in wb.sheetnames) else wb.active
    raw_rows = list(ws.iter_rows(values_only=True))
    wb.close()

    # Find first non-empty header row
    header_idx = 0
    for i, row in enumerate(raw_rows):
        if any(v is not None and str(v).strip() != "" for v in row):
            header_idx = i
            break
    if not raw_rows:
        raise ValueError("Excel 序列表为空。")

    raw_header = raw_rows[header_idx]
    columns = [
        str(v).strip() if (v is not None and str(v).strip() != "") else f"列{j+1}"
        for j, v in enumerate(raw_header)
    ]
    # Trim trailing completely empty columns
    while columns and all(
        (len(r) <= len(columns) - 1 or r[len(columns) - 1] is None or str(r[len(columns) - 1]).strip() == "")
        for r in raw_rows[header_idx + 1 :]
    ):
        if columns[-1].startswith("列"):
            columns.pop()
        else:
            break

    fn_col, sn_col = _guess_key_columns(columns)
    seq_rows: List[SequenceRow] = []
    idx = 0
    for r in raw_rows[header_idx + 1 :]:
        vals = [r[j] if j < len(r) else "" for j in range(len(columns))]
        if not any(v is not None and str(v).strip() != "" for v in vals):
            continue
        idx += 1
        fields = {columns[j]: ("" if vals[j] is None else vals[j]) for j in range(len(columns))}
        sl = str(fields.get(sn_col, "")).strip() or str(fields.get(fn_col, "")).strip() or f"Row_{idx}"
        seq_rows.append(SequenceRow(row_index=idx, fields=fields, sample_label=sl))

    return SequenceTable(
        source_path=xlsx_path,
        columns=columns,
        file_name_col=fn_col,
        sample_name_col=sn_col,
        rows=seq_rows,
    )


def parse_text_sequence(txt_path: str) -> SequenceTable:
    raw = open(txt_path, "rb").read()
    text = ""
    for enc in ("utf-8-sig", "gb18030", "utf-16", "latin1"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue

    lines = [l for l in text.splitlines() if l.strip()]
    if not lines:
        raise ValueError("序列表文件内容为空。")

    # Sniff delimiter (tab vs comma vs semicolon)
    first = lines[0]
    if "\t" in first:
        delim = "\t"
    elif "," in first:
        delim = ","
    elif ";" in first:
        delim = ";"
    else:
        delim = ","

    reader = list(csv.reader(lines, delimiter=delim))
    columns = [c.strip() or f"列{i+1}" for i, c in enumerate(reader[0])]
    fn_col, sn_col = _guess_key_columns(columns)

    seq_rows: List[SequenceRow] = []
    for idx, r in enumerate(reader[1:], start=1):
        if not any(c.strip() for c in r):
            continue
        fields = {columns[j]: (r[j].strip() if j < len(r) else "") for j in range(len(columns))}
        sl = str(fields.get(sn_col, "")).strip() or str(fields.get(fn_col, "")).strip() or f"Row_{idx}"
        seq_rows.append(SequenceRow(row_index=idx, fields=fields, sample_label=sl))

    return SequenceTable(
        source_path=txt_path,
        columns=columns,
        file_name_col=fn_col,
        sample_name_col=sn_col,
        rows=seq_rows,
    )


def load_sequence_file(path: str) -> SequenceTable:
    ext = os.path.splitext(path)[1].lower()
    if ext == ".spl":
        return parse_masslynx_spl(path)
    if ext in (".xlsx", ".xlsm"):
        return parse_excel_sequence(path)
    return parse_text_sequence(path)


def scan_raw_folder(raw_root: str) -> List[Dict[str, str]]:
    """Scan a folder for Waters .raw directories (checks direct children first, then 1 level deep)."""
    raw_dirs: List[str] = []
    if not os.path.isdir(raw_root):
        return []

    for entry in sorted(os.listdir(raw_root)):
        full = os.path.join(raw_root, entry)
        if os.path.isdir(full) and entry.lower().endswith(".raw"):
            raw_dirs.append(full)

    # If none directly inside, search subdirectories (e.g. MassLynx .PRO/Data/)
    if not raw_dirs:
        for dirpath, dirnames, _ in os.walk(raw_root):
            found = [d for d in sorted(dirnames) if d.lower().endswith(".raw")]
            for d in found:
                raw_dirs.append(os.path.join(dirpath, d))
            # Do not descend inside .raw folders
            dirnames[:] = [d for d in dirnames if not d.lower().endswith(".raw")]

    items: List[Dict[str, str]] = []
    for p in raw_dirs:
        base = os.path.basename(p)
        stem = base[:-4] if base.lower().endswith(".raw") else base
        hdr = parse_header_txt(p)
        items.append({
            "stem": stem,
            "path": p,
            "acquired_name": hdr.get("Acquired Name", stem),
            "sample_desc": hdr.get("Sample Description", ""),
            "vial": hdr.get("Bottle Number", ""),
            "date": hdr.get("Acquired Date", ""),
            "time": hdr.get("Acquired Time", ""),
            "instrument": hdr.get("Instrument", ""),
        })
    return items


def build_sequence_from_raw_folder(raw_root: str) -> SequenceTable:
    """Create a sequence table automatically from .raw folders when user doesn't select a SPL file."""
    raw_items = scan_raw_folder(raw_root)
    columns = ["序号", "FILE_NAME", "FILE_TEXT", "SAMPLE_LOCATION", "采集日期", "采集时间"]
    rows: List[SequenceRow] = []
    for idx, it in enumerate(raw_items, start=1):
        fields = {
            "序号": idx,
            "FILE_NAME": it["stem"],
            "FILE_TEXT": it["sample_desc"],
            "SAMPLE_LOCATION": it["vial"],
            "采集日期": it["date"],
            "采集时间": it["time"],
        }
        rows.append(SequenceRow(
            row_index=idx,
            fields=fields,
            raw_name=it["stem"],
            raw_path=it["path"],
            match_status="已匹配",
            sample_label=it["sample_desc"] or it["stem"],
        ))
    return SequenceTable(
        source_path="(自动从RAW目录生成)",
        columns=columns,
        file_name_col="FILE_NAME",
        sample_name_col="FILE_TEXT",
        rows=rows,
    )


def _norm_key(val: Any) -> str:
    s = str(val or "").strip()
    if s.lower().endswith(".raw"):
        s = s[:-4]
    return s.lower()


def match_sequence_with_raws(
    seq: SequenceTable,
    raw_root: str,
    file_name_col: Optional[str] = None,
    include_unlisted_raws: bool = False,
) -> Tuple[SequenceTable, Dict[str, int]]:
    """
    Match sequence rows against .raw folders in raw_root.
    Returns (updated SequenceTable copy, stats dict).
    """
    raw_items = scan_raw_folder(raw_root)
    by_stem: Dict[str, Dict[str, str]] = {_norm_key(it["stem"]): it for it in raw_items}
    by_acq: Dict[str, Dict[str, str]] = {_norm_key(it["acquired_name"]): it for it in raw_items}
    # Map unique Sample Description -> raw item (only when unambiguous)
    desc_counts: Dict[str, List[Dict[str, str]]] = {}
    for it in raw_items:
        dk = _norm_key(it["sample_desc"])
        if dk:
            desc_counts.setdefault(dk, []).append(it)
    by_unique_desc = {k: v[0] for k, v in desc_counts.items() if len(v) == 1}

    fn_col = file_name_col or seq.file_name_col
    matched_paths = set()
    new_rows: List[SequenceRow] = []
    n_matched = 0
    n_unmatched = 0

    for idx, row in enumerate(seq.rows, start=1):
        key_val = _norm_key(row.fields.get(fn_col, ""))
        desc_val = _norm_key(row.fields.get(seq.sample_name_col, ""))

        hit = None
        if key_val and key_val in by_stem:
            hit = by_stem[key_val]
        elif key_val and key_val in by_acq:
            hit = by_acq[key_val]
        elif key_val and key_val in by_unique_desc:
            hit = by_unique_desc[key_val]
        elif not key_val and desc_val and desc_val in by_unique_desc:
            hit = by_unique_desc[desc_val]

        if hit:
            matched_paths.add(hit["path"])
            n_matched += 1
            new_rows.append(SequenceRow(
                row_index=idx,
                fields=dict(row.fields),
                raw_name=hit["stem"],
                raw_path=hit["path"],
                match_status="已匹配",
                sample_label=row.sample_label or hit["sample_desc"] or hit["stem"],
            ))
        else:
            n_unmatched += 1
            new_rows.append(SequenceRow(
                row_index=idx,
                fields=dict(row.fields),
                raw_name="",
                raw_path=None,
                match_status="未找到RAW",
                sample_label=row.sample_label,
            ))

    unlisted = [it for it in raw_items if it["path"] not in matched_paths]
    if include_unlisted_raws:
        for it in unlisted:
            idx = len(new_rows) + 1
            fields = {c: "" for c in seq.columns}
            if fn_col in fields:
                fields[fn_col] = it["stem"]
            if seq.sample_name_col in fields and seq.sample_name_col != fn_col:
                fields[seq.sample_name_col] = it["sample_desc"]
            if "SAMPLE_LOCATION" in fields:
                fields["SAMPLE_LOCATION"] = it["vial"]
            new_rows.append(SequenceRow(
                row_index=idx,
                fields=fields,
                raw_name=it["stem"],
                raw_path=it["path"],
                match_status="目录补充RAW",
                sample_label=it["sample_desc"] or it["stem"],
            ))

    out = SequenceTable(
        source_path=seq.source_path,
        columns=list(seq.columns),
        file_name_col=fn_col,
        sample_name_col=seq.sample_name_col,
        rows=new_rows,
    )
    stats = {
        "seq_total": len(seq.rows),
        "raw_total": len(raw_items),
        "matched": n_matched,
        "unmatched": n_unmatched,
        "unlisted_raws": len(unlisted),
    }
    return out, stats
