"""
Excel exporter for WatersMassQuant (bilingual: zh / en).

Generates a clean, lab-ready .xlsx workbook:
- Sheet 1: Peak Area Summary (Original sequence columns + Peak Area per selected channel)
- Sheet 2: Integration Details (Sequence + Area, Apex RT, Peak Height, RT Range, Mode)
- Sheet 3: Method & Parameters (Full audit trail)
"""
from __future__ import annotations

import datetime
from typing import Dict, List, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from core.integrator import IntegrationParams, PeakResult, smooth_label
from core.spl_parser import SequenceTable
from core.waters_raw import ChannelInfo


_HEADER_FILL = PatternFill(start_color="0F4C75", end_color="0F4C75", fill_type="solid")
_ZEBRA_FILL = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
_WARN_FILL = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
_HEADER_FONT = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF")
_BODY_FONT = Font(name="Microsoft YaHei", size=10, color="0F172A")
_THIN_SIDE = Side(style="thin", color="CBD5E1")
_BORDER = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE)


_I18N = {
    "zh": {
        "sheet_summary": "峰面积汇总",
        "sheet_detail": "完整积分明细",
        "sheet_method": "方法与参数",
        "area_suffix": "峰面积",
        "rt_suffix": "峰顶RT(min)",
        "height_suffix": "峰高",
        "range_suffix": "积分区间(min)",
        "mode_suffix": "积分方式",
        "col_status": "匹配状态",
        "col_raw": "RAW文件",
        "status_matched": "已匹配",
        "status_unmatched": "未找到RAW",
        "status_unlisted": "目录补充RAW",
        "not_found": "未检出",
        "no_raw": "无RAW",
        "mode_manual": "手动微调",
        "mode_fixed": "固定窗口",
        "mode_auto": "自动寻峰",
        "meta_item": "项目",
        "meta_val": "参数/说明",
        "meta_time": "导出时间",
        "meta_spl": "序列表文件",
        "meta_raw": "RawData 目录",
        "meta_rows": "序列表行数",
        "meta_matched": "已匹配 RAW 数",
        "meta_ch": "已选通道",
        "meta_params": "积分参数",
        "desc_auto": "自动寻峰积分",
        "desc_fixed": "固定时间窗口积分",
        "desc_bl_on": "扣除两端连线基线",
        "desc_bl_off": "未扣基线(零基线)",
        "desc_win": "窗口",
        "desc_unit": "单位",
        "unit_min": "强度×min",
        "unit_sec": "强度×sec",
    },
    "en": {
        "sheet_summary": "Peak Area Summary",
        "sheet_detail": "Integration Details",
        "sheet_method": "Method & Parameters",
        "area_suffix": "Area",
        "rt_suffix": "Apex RT (min)",
        "height_suffix": "Height",
        "range_suffix": "Window (min)",
        "mode_suffix": "Mode",
        "col_status": "Match Status",
        "col_raw": "RAW Folder",
        "status_matched": "Matched",
        "status_unmatched": "Missing RAW",
        "status_unlisted": "Unlisted RAW",
        "not_found": "Not Found",
        "no_raw": "No RAW",
        "mode_manual": "Manual",
        "mode_fixed": "Fixed Window",
        "mode_auto": "Auto Peak",
        "meta_item": "Item",
        "meta_val": "Value / Description",
        "meta_time": "Export Time",
        "meta_spl": "Sequence File",
        "meta_raw": "RawData Folder",
        "meta_rows": "Sequence Rows",
        "meta_matched": "Matched RAW Count",
        "meta_ch": "Selected Channel",
        "meta_params": "Integration Parameters",
        "desc_auto": "Auto Peak Detection",
        "desc_fixed": "Fixed Time Window",
        "desc_bl_on": "Linear Baseline Subtraction",
        "desc_bl_off": "Zero Baseline",
        "desc_win": "Window",
        "desc_unit": "Unit",
        "unit_min": "Intensity*min",
        "unit_sec": "Intensity*sec",
    },
}


def _short_channel_title(ch: ChannelInfo) -> str:
    """Compact column title for Excel headers."""
    if ch.kind == "MRM":
        base = f"{ch.parent_mz:.2f}→{ch.daughter_mz:.2f}"
        return f"{ch.compound_name}({base})" if ch.compound_name else base
    if ch.kind == "SIR":
        base = f"SIR {ch.parent_mz:.2f}"
        return f"{ch.compound_name}({base})" if ch.compound_name else base
    if ch.kind == "XIC":
        base = f"XIC {ch.parent_mz:.2f}±{ch.mz_tol:g}"
        return f"{ch.compound_name}({base})" if ch.compound_name else base
    if ch.kind == "TIC":
        base = f"F{ch.func_index} TIC"
        return f"{ch.compound_name}({base})" if ch.compound_name else base
    return ch.compound_name or ch.label


def _translate_status(raw_status: str, t: Dict[str, str]) -> str:
    if raw_status == "已匹配":
        return t["status_matched"]
    if raw_status == "未找到RAW":
        return t["status_unmatched"]
    if raw_status == "目录补充RAW":
        return t["status_unlisted"]
    return raw_status


def _style_sheet(ws, n_cols: int, n_rows: int, num_formats: Dict[int, str], warn_rows: set) -> None:
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = f"A1:{get_column_letter(n_cols)}{max(n_rows, 1)}"

    for c in range(1, n_cols + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _BORDER
    ws.row_dimensions[1].height = 24

    for r in range(2, n_rows + 1):
        is_warn = r in warn_rows
        fill = _WARN_FILL if is_warn else (_ZEBRA_FILL if r % 2 == 1 else None)
        for c in range(1, n_cols + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = _BODY_FONT
            cell.border = _BORDER
            if fill is not None:
                cell.fill = fill
            if c in num_formats and isinstance(cell.value, (int, float)):
                cell.number_format = num_formats[c]
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    for c in range(1, n_cols + 1):
        max_len = 0
        for r in range(1, n_rows + 1):
            v = ws.cell(row=r, column=c).value
            if v is None:
                continue
            s = str(v)
            w = sum(2 if ord(ch) > 127 else 1 for ch in s)
            if w > max_len:
                max_len = w
        ws.column_dimensions[get_column_letter(c)].width = min(max(max_len + 3, 10), 36)


def export_results_excel(
    out_path: str,
    seq: SequenceTable,
    raw_root: str,
    selected_channels: List[ChannelInfo],
    channel_params: Dict[str, IntegrationParams],
    results: Dict[Tuple[int, str], PeakResult],
    lang: str = "zh",
) -> None:
    """Export integration results to an Excel (.xlsx) workbook in zh or en."""
    t = _I18N["en" if lang == "en" else "zh"]
    wb = openpyxl.Workbook()

    # Sheet 1: Peak Area Summary
    ws1 = wb.active
    ws1.title = t["sheet_summary"]

    seq_cols = list(seq.columns)
    area_headers = [f"{_short_channel_title(ch)} {t['area_suffix']}" for ch in selected_channels]
    headers1 = seq_cols + area_headers
    ws1.append(headers1)

    num_fmt1: Dict[int, str] = {len(seq_cols) + 1 + j: "0.000" for j in range(len(selected_channels))}
    warn_rows1 = set()
    for r_idx, row in enumerate(seq.rows, start=2):
        line = [row.fields.get(c, "") for c in seq_cols]
        if row.raw_path is None:
            warn_rows1.add(r_idx)
        for ch in selected_channels:
            res = results.get((row.row_index, ch.key))
            if row.raw_path is None or res is None:
                line.append("")
            else:
                line.append(round(res.area, 3))
        ws1.append(line)

    _style_sheet(ws1, len(headers1), len(seq.rows) + 1, num_fmt1, warn_rows1)

    # Sheet 2: Integration Details
    ws2 = wb.create_sheet(title=t["sheet_detail"])
    headers2 = list(seq_cols) + [t["col_status"], t["col_raw"]]
    num_fmt2: Dict[int, str] = {}
    col_cursor = len(headers2)
    for ch in selected_channels:
        short = _short_channel_title(ch)
        headers2.extend([
            f"{short} {t['area_suffix']}",
            f"{short} {t['rt_suffix']}",
            f"{short} {t['height_suffix']}",
            f"{short} {t['range_suffix']}",
            f"{short} {t['mode_suffix']}",
        ])
        num_fmt2[col_cursor + 1] = "0.000"
        num_fmt2[col_cursor + 2] = "0.000"
        num_fmt2[col_cursor + 3] = "0.0"
        col_cursor += 5
    ws2.append(headers2)

    warn_rows2 = set()
    for r_idx, row in enumerate(seq.rows, start=2):
        line = [row.fields.get(c, "") for c in seq_cols] + [_translate_status(row.match_status, t), row.raw_name]
        if row.raw_path is None:
            warn_rows2.add(r_idx)
        for ch in selected_channels:
            res = results.get((row.row_index, ch.key))
            if row.raw_path is None or res is None or not res.found:
                line.extend(["", "", "", "", t["not_found"] if row.raw_path else t["no_raw"]])
            else:
                mode_str = t["mode_manual"] if res.is_manual else (
                    t["mode_fixed"] if channel_params[ch.key].mode == "fixed_window" else t["mode_auto"]
                )
                line.extend([
                    round(res.area, 3),
                    round(res.apex_rt, 3),
                    round(res.height, 1),
                    f"{res.start_rt:.3f}–{res.end_rt:.3f}",
                    mode_str,
                ])
        ws2.append(line)

    _style_sheet(ws2, len(headers2), len(seq.rows) + 1, num_fmt2, warn_rows2)

    # Sheet 3: Method & Parameters
    ws3 = wb.create_sheet(title=t["sheet_method"])
    ws3.append([t["meta_item"], t["meta_val"]])
    ws3.append([t["meta_time"], datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    ws3.append([t["meta_spl"], seq.source_path])
    ws3.append([t["meta_raw"], raw_root])
    ws3.append([t["meta_rows"], len(seq.rows)])
    ws3.append([t["meta_matched"], sum(1 for r in seq.rows if r.raw_path is not None)])
    ws3.append(["", ""])
    ws3.append([t["meta_ch"], t["meta_params"]])
    for ch in selected_channels:
        p = channel_params.get(ch.key, IntegrationParams())
        mode_txt = t["desc_auto"] if p.mode == "auto_peak" else t["desc_fixed"]
        bl_txt = t["desc_bl_on"] if p.subtract_baseline else t["desc_bl_off"]
        sm_txt = smooth_label(p, lang=lang)
        unit_txt = t["unit_min"] if p.area_unit == "min" else t["unit_sec"]
        desc = f"{mode_txt} | {t['desc_win']} {p.rt_start:.3f}–{p.rt_end:.3f} min | {bl_txt} | {sm_txt} | {t['desc_unit']}: {unit_txt}"
        ws3.append([ch.label, desc])

    _style_sheet(ws3, 2, ws3.max_row, {}, set())
    ws3.column_dimensions["A"].width = 38
    ws3.column_dimensions["B"].width = 82

    wb.save(out_path)
