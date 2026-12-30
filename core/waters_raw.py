"""
Waters MassLynx .raw directory parser (pure Python + NumPy, zero vendor DLL needed).

Supports:
- MRM / SIR functions (2-byte packed16 and 4-byte packed32 _FUNCxxx.DAT)
- Full-scan MS functions (6-byte and 8-byte _FUNCxxx.DAT) with on-the-fly TIC and XIC extraction
- Analog / UV / DAD / ELSD / CAD channels (_CHROMS.INF + _CHROxxx.DAT)
- Transition parent/daughter m/z labels from _FUNCTNS.INF
- Compound names from _FUNCxxx.CMP
- Polarity from _extern.inf
- Sample metadata from _HEADER.TXT
"""
from __future__ import annotations

import os
import re
import struct
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple

import numpy as np


_FUNCTNS_RECORD_SIZE = 416
_FUNC_TYPE_MASK = 0x1F
_FUNC_TYPE_MS_SCAN = 0
_FUNC_TYPE_SIR = 1
_FUNC_TYPE_MRM = 9
_FUNC_TYPE_DIODE_ARRAY = 12

# Lookup tables for 6-byte packed scan format
_FUNC6_KEY_POW2 = 2.0 ** (np.arange(32) - 23)
_FUNC6_VAL_POW4 = (4 ** np.arange(16)).astype(np.int64)


@dataclass
class ChannelInfo:
    """Descriptor for one selectable chromatographic channel."""
    key: str                  # Unique stable identifier, e.g. "F2:C2" or "F1:TIC" or "XIC:F1:412.06±0.5"
    label: str                # Human-readable display label
    func_index: int           # 1-based function index (0 for analog)
    channel_index: int        # 0-based channel index within function (-1 for TIC, -2 for custom XIC)
    kind: str                 # "MRM", "SIR", "TIC", "XIC", "ANALOG"
    polarity: str = ""        # "ES+", "ES-", ""
    parent_mz: float = 0.0
    daughter_mz: float = 0.0
    compound_name: str = ""
    mz_tol: float = 0.5       # Used when kind == "XIC"
    max_intensity: float = 0.0


@dataclass
class FunctionData:
    """Parsed data for a single _FUNCxxx.DAT file."""
    func_index: int           # 1-based
    func_type: int
    polarity: str
    bytes_per_pair: int
    times: np.ndarray         # 1D float64 (minutes)
    is_scan: bool             # True for 6/8-byte scan data, False for MRM/SIR fixed-channel matrix
    # For MRM/SIR fixed-channel functions:
    parent_mzs: np.ndarray = field(default_factory=lambda: np.array([], dtype=np.float64))
    daughter_mzs: np.ndarray = field(default_factory=lambda: np.array([], dtype=np.float64))
    compound_names: List[str] = field(default_factory=list)
    intensities: Optional[np.ndarray] = None  # shape (n_scans, n_channels)
    # For Full-Scan functions (6/8-byte):
    pair_counts: Optional[np.ndarray] = None  # shape (n_scans,)
    scan_mzs: Optional[np.ndarray] = None     # flat 1D float64
    scan_ints: Optional[np.ndarray] = None    # flat 1D float64
    tic: Optional[np.ndarray] = None          # shape (n_scans,)


@dataclass
class RawSampleData:
    """Parsed representation of one Waters .raw folder."""
    path: str
    name: str                 # Folder basename without .raw
    header: Dict[str, str]
    functions: Dict[int, FunctionData]
    analogs: Dict[str, Tuple[np.ndarray, np.ndarray, str]]  # key -> (times, values, label)

    def list_channels(self) -> List[ChannelInfo]:
        channels: List[ChannelInfo] = []
        for fidx in sorted(self.functions.keys()):
            fd = self.functions[fidx]
            pol_tag = f"ES{fd.polarity}" if fd.polarity in ("+", "-") else (fd.polarity or "")
            prefix = f"F{fidx} {pol_tag}".strip()

            if not fd.is_scan and fd.intensities is not None:
                n_ch = fd.intensities.shape[1]
                for ci in range(n_ch):
                    pmz = float(fd.parent_mzs[ci]) if ci < len(fd.parent_mzs) else 0.0
                    dmz = float(fd.daughter_mzs[ci]) if ci < len(fd.daughter_mzs) else 0.0
                    cname = fd.compound_names[ci] if ci < len(fd.compound_names) else ""
                    if dmz > 0.0:
                        kind = "MRM"
                        base = f"{pmz:.2f} → {dmz:.2f}"
                    else:
                        kind = "SIR"
                        base = f"SIR {pmz:.2f}"
                    if cname:
                        label = f"[{prefix}] {base} ({cname})"
                    else:
                        label = f"[{prefix}] {base}"
                    max_i = float(np.max(fd.intensities[:, ci])) if fd.intensities.size > 0 else 0.0
                    channels.append(ChannelInfo(
                        key=f"F{fidx}:C{ci}",
                        label=label,
                        func_index=fidx,
                        channel_index=ci,
                        kind=kind,
                        polarity=pol_tag,
                        parent_mz=pmz,
                        daughter_mz=dmz,
                        compound_name=cname,
                        max_intensity=max_i,
                    ))
                # Also expose Function TIC
                tic_arr = fd.tic if fd.tic is not None else np.sum(fd.intensities, axis=1)
                channels.append(ChannelInfo(
                    key=f"F{fidx}:TIC",
                    label=f"[{prefix}] TIC (总离子流)",
                    func_index=fidx,
                    channel_index=-1,
                    kind="TIC",
                    polarity=pol_tag,
                    max_intensity=float(np.max(tic_arr)) if tic_arr.size > 0 else 0.0,
                ))
            elif fd.is_scan:
                tic_arr = fd.tic if fd.tic is not None else np.zeros_like(fd.times)
                channels.append(ChannelInfo(
                    key=f"F{fidx}:TIC",
                    label=f"[{prefix}] Full Scan TIC (可提取XIC)",
                    func_index=fidx,
                    channel_index=-1,
                    kind="TIC",
                    polarity=pol_tag,
                    max_intensity=float(np.max(tic_arr)) if tic_arr.size > 0 else 0.0,
                ))

        for akey, (atimes, avals, alabel) in self.analogs.items():
            channels.append(ChannelInfo(
                key=akey,
                label=f"[Analog] {alabel}",
                func_index=0,
                channel_index=0,
                kind="ANALOG",
                max_intensity=float(np.max(avals)) if avals.size > 0 else 0.0,
            ))
        return channels

    def get_chromatogram(self, channel: ChannelInfo) -> Tuple[np.ndarray, np.ndarray]:
        """Return (times_min, intensities) for a given ChannelInfo."""
        if channel.kind == "ANALOG":
            if channel.key in self.analogs:
                t, y, _ = self.analogs[channel.key]
                return t, y
            return np.array([], dtype=np.float64), np.array([], dtype=np.float64)

        fd = self.functions.get(channel.func_index)
        if fd is None:
            return np.array([], dtype=np.float64), np.array([], dtype=np.float64)

        if channel.kind in ("MRM", "SIR"):
            if fd.intensities is not None and 0 <= channel.channel_index < fd.intensities.shape[1]:
                return fd.times, fd.intensities[:, channel.channel_index]
            return np.array([], dtype=np.float64), np.array([], dtype=np.float64)

        if channel.kind == "TIC":
            if fd.tic is not None:
                return fd.times, fd.tic
            if fd.intensities is not None:
                return fd.times, np.sum(fd.intensities, axis=1)
            return fd.times, np.zeros_like(fd.times)

        if channel.kind == "XIC":
            return extract_xic_from_function(fd, channel.parent_mz, channel.mz_tol)

        return np.array([], dtype=np.float64), np.array([], dtype=np.float64)


def extract_xic_from_function(fd: FunctionData, target_mz: float, mz_tol: float = 0.5) -> Tuple[np.ndarray, np.ndarray]:
    """Extract an XIC trace from a scan (or fallback MRM/SIR) function."""
    if not fd.is_scan:
        # Fallback: sum channels whose parent_mz (or daughter_mz) falls within tolerance
        if fd.intensities is None or fd.intensities.size == 0:
            return fd.times, np.zeros_like(fd.times)
        mask = np.abs(fd.parent_mzs - target_mz) <= mz_tol
        if not np.any(mask) and fd.daughter_mzs.size > 0:
            mask = np.abs(fd.daughter_mzs - target_mz) <= mz_tol
        if np.any(mask):
            return fd.times, np.sum(fd.intensities[:, mask], axis=1)
        return fd.times, np.zeros_like(fd.times)

    if fd.scan_mzs is None or fd.scan_ints is None or fd.pair_counts is None:
        return fd.times, np.zeros_like(fd.times)

    n_scans = fd.times.size
    if n_scans == 0 or fd.scan_mzs.size == 0:
        return fd.times, np.zeros(n_scans, dtype=np.float64)

    lo = target_mz - mz_tol
    hi = target_mz + mz_tol
    in_win = (fd.scan_mzs >= lo) & (fd.scan_mzs <= hi)

    # Fast vectorized sum per scan using np.add.reduceat
    filtered = np.where(in_win, fd.scan_ints, 0.0)
    ends = np.cumsum(fd.pair_counts)
    starts = np.empty_like(ends)
    starts[0] = 0
    starts[1:] = ends[:-1]

    xic = np.zeros(n_scans, dtype=np.float64)
    nonzero = fd.pair_counts > 0
    if np.any(nonzero):
        # Use cumsum difference for O(N) exact scan summation (handles zero-count scans cleanly)
        cs = np.concatenate(([0.0], np.cumsum(filtered)))
        xic = cs[ends] - cs[starts]
    return fd.times, xic


def _find_file(directory: str, target_name: str) -> Optional[str]:
    target_lower = target_name.lower()
    try:
        for fn in os.listdir(directory):
            if fn.lower() == target_lower:
                return os.path.join(directory, fn)
    except OSError:
        return None
    return None


def parse_header_txt(raw_dir: str) -> Dict[str, str]:
    """Read key-value metadata from _HEADER.TXT."""
    info: Dict[str, str] = {}
    hdr_path = _find_file(raw_dir, "_HEADER.TXT")
    if not hdr_path:
        return info
    try:
        with open(hdr_path, "r", encoding="latin1", errors="replace") as f:
            for line in f:
                line = line.strip()
                if line.startswith("$$ "):
                    body = line[3:]
                    if ":" in body:
                        k, v = body.split(":", 1)
                        info[k.strip()] = v.strip()
    except OSError:
        pass
    return info


def _parse_polarities(raw_dir: str) -> List[str]:
    polarities: List[str] = []
    ext_path = _find_file(raw_dir, "_extern.inf")
    if not ext_path:
        return polarities
    try:
        with open(ext_path, "rb") as f:
            lines = f.read().decode("latin1", errors="ignore").splitlines()
    except OSError:
        return polarities

    for i, line in enumerate(lines):
        if line.startswith("Instrument Parameters"):
            for j in range(i + 1, min(i + 5, len(lines))):
                if lines[j].strip().startswith("Polarity"):
                    val = lines[j].split("\t")[-1].strip()
                    if val.endswith("+") or "Pos" in val:
                        polarities.append("+")
                    elif val.endswith("-") or "Neg" in val:
                        polarities.append("-")
                    else:
                        polarities.append(val)
                    break
        elif re.match(r"^Function\s+\d+", line):
            for j in range(i + 1, min(i + 5, len(lines))):
                if lines[j].strip().startswith("Polarity"):
                    val = lines[j].split("\t")[-1].strip()
                    polarities.append("+" if val.endswith("+") else ("-" if val.endswith("-") else val))
                    break
    return polarities


def _parse_calibrations(header: Dict[str, str]) -> Dict[int, List[float]]:
    calibs: Dict[int, List[float]] = {}
    for k, v in header.items():
        m = re.match(r"^Cal Function\s+(\d+)$", k)
        if m:
            fidx = int(m.group(1))
            parts = [p.strip() for p in v.split(",")]
            nums = []
            for p in parts:
                try:
                    nums.append(float(p))
                except ValueError:
                    break
            if nums:
                calibs[fidx] = nums
    return calibs


def _parse_functns_inf(raw_dir: str) -> Tuple[List[int], np.ndarray, np.ndarray]:
    """Return (func_types, parent_mzs_2d, daughter_mzs_2d) from _FUNCTNS.INF."""
    inf_path = _find_file(raw_dir, "_FUNCTNS.INF")
    if not inf_path:
        return [], np.zeros((0, 32), dtype=np.float32), np.zeros((0, 32), dtype=np.float32)
    with open(inf_path, "rb") as f:
        raw = f.read()
    num_funcs = len(raw) // _FUNCTNS_RECORD_SIZE
    if num_funcs == 0:
        return [], np.zeros((0, 32), dtype=np.float32), np.zeros((0, 32), dtype=np.float32)

    func_types = [raw[i * _FUNCTNS_RECORD_SIZE] & _FUNC_TYPE_MASK for i in range(num_funcs)]
    parents = np.ndarray((num_funcs, 32), "<f", raw, 160, (_FUNCTNS_RECORD_SIZE, 4)).copy()
    daughters = np.ndarray((num_funcs, 32), "<f", raw, 288, (_FUNCTNS_RECORD_SIZE, 4)).copy()
    return func_types, parents, daughters


def _decode_cstr(raw: bytes) -> str:
    body = raw.split(b"\x00", 1)[0]
    if not body:
        return ""
    for enc in ("utf-8", "gb18030", "latin1"):
        try:
            s = body.decode(enc).strip()
            if s:
                return s
        except UnicodeDecodeError:
            continue
    return ""


def _parse_cmp_names(raw_dir: str, func_index: int, n_channels: int) -> List[str]:
    """Extract compound names per channel from _FUNCxxx.CMP (12-byte header + 1024B/ch; 0..255=name, 256..511=formula)."""
    names = [""] * n_channels
    cmp_path = _find_file(raw_dir, f"_FUNC{func_index:03d}.CMP")
    if not cmp_path:
        return names
    try:
        with open(cmp_path, "rb") as f:
            b = f.read()
    except OSError:
        return names

    if len(b) >= 12 + n_channels * 1024:
        for ci in range(n_channels):
            blk = b[12 + ci * 1024 : 12 + (ci + 1) * 1024]
            name = _decode_cstr(blk[:256])
            if name:
                names[ci] = name
    return names


def _parse_func_idx(idx_path: str, dat_path: str) -> Tuple[np.ndarray, np.ndarray, int]:
    """Parse 22-byte records in _FUNCxxx.IDX."""
    idx_size = os.path.getsize(idx_path)
    num_scans = idx_size // 22
    if num_scans == 0:
        return np.array([], dtype=np.float64), np.array([], dtype=np.int64), 0

    with open(idx_path, "rb") as f:
        raw_bytes = f.read(num_scans * 22)

    offsets = np.ndarray(num_scans, "<I", raw_bytes, 0, 22).copy()
    pair_counts = (np.ndarray(num_scans, "<I", raw_bytes, 4, 22) & 0x3FFFFF).astype(np.int64)
    times = np.ndarray(num_scans, "<f", raw_bytes, 12, 22).astype(np.float64)

    dat_size = os.path.getsize(dat_path)
    nonzero = pair_counts != 0
    if not np.any(nonzero):
        return times, pair_counts, 0
    final_offset = int(offsets[nonzero][-1])
    final_count = int(pair_counts[nonzero][-1])
    bytes_per_pair = (dat_size - final_offset) // final_count if final_count > 0 else 0
    return times, pair_counts, bytes_per_pair


def _calibrate_mzs(mzs: np.ndarray, coeffs: Optional[List[float]]) -> np.ndarray:
    if not coeffs:
        return mzs
    # Skip identity calibration [0.0, 1.0]
    if len(coeffs) == 2 and coeffs[0] == 0.0 and coeffs[1] == 1.0:
        return mzs
    out = np.zeros(mzs.size, dtype=np.float64)
    p = np.ones(mzs.size, dtype=np.float64)
    for c in coeffs:
        out += c * p
        p *= mzs
    return out


def _calc_frac_u64(frac_bits: np.ndarray, num_bits: np.ndarray) -> np.ndarray:
    exponent = np.uint64(0x3FF << 52)
    base = frac_bits << (52 - num_bits)
    fracs = (exponent | base).view(np.float64)
    return fracs - 1.0


def _decode_dat2(dat_path: str, pair_counts: np.ndarray, n_channels: int) -> np.ndarray:
    """Decode Waters 2-byte packed16 format (standard TQD MRM/SIR)."""
    total = int(np.sum(pair_counts))
    with open(dat_path, "rb") as f:
        raw_bytes = f.read(total * 2)
    raw_values = np.frombuffer(raw_bytes, dtype="<u2")
    val_base = (raw_values >> 3).astype(np.uint64)
    val_pow = (raw_values & 0x7).astype(np.uint64)
    values = (val_base * (np.uint64(4) ** val_pow)).astype(np.float64)
    if n_channels <= 0:
        n_channels = int(pair_counts[pair_counts > 0][0]) if np.any(pair_counts > 0) else 1
    if values.size == pair_counts.size * n_channels:
        return values.reshape((pair_counts.size, n_channels))
    # Fallback for variable pair counts per scan
    out = np.zeros((pair_counts.size, n_channels), dtype=np.float64)
    pos = 0
    for i, cnt in enumerate(pair_counts):
        c = min(int(cnt), n_channels)
        if c > 0:
            out[i, :c] = values[pos : pos + c]
        pos += int(cnt)
    return out


def _decode_dat4(dat_path: str, pair_counts: np.ndarray, n_channels: int) -> np.ndarray:
    """Decode Waters 4-byte packed32 format."""
    total = int(np.sum(pair_counts))
    with open(dat_path, "rb") as f:
        raw_bytes = f.read(total * 4)
    raw_values = np.frombuffer(raw_bytes, dtype="<u4")
    val_powers = (raw_values >> 22).astype(np.int32)
    val_bases = (raw_values & 0x1FFFFF).astype(np.float64) / 1024.0
    values = val_bases * (2.0 ** (val_powers - 10))
    if n_channels <= 0:
        n_channels = int(pair_counts[pair_counts > 0][0]) if np.any(pair_counts > 0) else 1
    if values.size == pair_counts.size * n_channels:
        return values.reshape((pair_counts.size, n_channels))
    out = np.zeros((pair_counts.size, n_channels), dtype=np.float64)
    pos = 0
    for i, cnt in enumerate(pair_counts):
        c = min(int(cnt), n_channels)
        if c > 0:
            out[i, :c] = values[pos : pos + c]
        pos += int(cnt)
    return out


def _decode_dat6(dat_path: str, pair_counts: np.ndarray, calib: Optional[List[float]]) -> Tuple[np.ndarray, np.ndarray]:
    """Decode Waters 6-byte full-scan format -> (flat_mzs, flat_intensities)."""
    total = int(np.sum(pair_counts))
    if total == 0:
        return np.array([], dtype=np.float64), np.array([], dtype=np.float64)
    with open(dat_path, "rb") as f:
        raw_bytes = f.read(total * 6)
    raw_u32 = np.ndarray(total, "<u4", raw_bytes, 2, 6)
    key_bases = raw_u32 >> 9
    mzs = key_bases.astype(np.float64) * _FUNC6_KEY_POW2[(raw_u32 & 0x1F0) >> 4]
    mzs = _calibrate_mzs(mzs, calib)
    val_bases = np.ndarray(total, "<i2", raw_bytes, 0, 6).astype(np.float64)
    ints = val_bases * _FUNC6_VAL_POW4[raw_u32 & 0xF]
    return mzs, ints


def _decode_dat8(dat_path: str, pair_counts: np.ndarray, calib: Optional[List[float]]) -> Tuple[np.ndarray, np.ndarray]:
    """Decode Waters 8-byte full-scan format -> (flat_mzs, flat_intensities)."""
    total = int(np.sum(pair_counts))
    if total == 0:
        return np.array([], dtype=np.float64), np.array([], dtype=np.float64)
    with open(dat_path, "rb") as f:
        raw_bytes = f.read(total * 8)
    raw_u64 = np.frombuffer(raw_bytes, dtype="<u8")
    key_bits = raw_u64 >> 28
    val_bits = raw_u64 & np.uint64(0xFFFFFFF)

    num_keyint_bits = key_bits >> 31
    keyint_masks = (np.uint64(1) << num_keyint_bits) - np.uint64(1)
    num_keyfrac_bits = np.uint64(31) - num_keyint_bits
    keyfrac_masks = (np.uint64(1) << num_keyfrac_bits) - np.uint64(1)
    keyints = (key_bits >> num_keyfrac_bits) & keyint_masks
    keyfracs = _calc_frac_u64(key_bits & keyfrac_masks, num_keyfrac_bits)
    mzs = keyints.astype(np.float64) + keyfracs
    mzs = _calibrate_mzs(mzs, calib)

    num_valint_bits = val_bits >> 22
    num_shifted = np.where(num_valint_bits > 21, num_valint_bits - 21, 0).astype(np.uint64)
    num_valint_bits = np.minimum(num_valint_bits, np.uint64(21))
    valint_masks = (np.uint64(1) << num_valint_bits) - np.uint64(1)
    num_valfrac_bits = np.uint64(21) - num_valint_bits
    valfrac_masks = (np.uint64(1) << num_valfrac_bits) - np.uint64(1)
    valints = ((val_bits >> num_valfrac_bits) & valint_masks) << num_shifted
    valfracs = _calc_frac_u64(val_bits & valfrac_masks, num_valfrac_bits)
    ints = valints.astype(np.float64) + valfracs
    return mzs, ints


def _parse_analogs(raw_dir: str) -> Dict[str, Tuple[np.ndarray, np.ndarray, str]]:
    analogs: Dict[str, Tuple[np.ndarray, np.ndarray, str]] = {}
    chro_inf = _find_file(raw_dir, "_CHROMS.INF")
    if not chro_inf:
        return analogs
    try:
        with open(chro_inf, "r", encoding="latin1", errors="ignore") as f:
            f.seek(0x84)
            names = []
            size = os.path.getsize(chro_inf)
            while f.tell() < size:
                chunk = f.read(0x55)
                if not chunk:
                    break
                line = re.sub(r"[\x00-\x04]|\$CC\$|\([0-9]*\)", "", chunk).strip()
                if line:
                    names.append(line.split(",")[0].strip())
    except OSError:
        return analogs

    for i, label in enumerate(names, start=1):
        dat = _find_file(raw_dir, f"_CHRO{i:03d}.DAT")
        if not dat:
            continue
        size = os.path.getsize(dat)
        if size <= 0x80:
            continue
        n_pts = (size - 0x80) // 8
        if n_pts <= 0:
            continue
        with open(dat, "rb") as f:
            raw = f.read(0x80 + n_pts * 8)
        times = np.ndarray(n_pts, "<f", raw, 0x80, 8).astype(np.float64)
        vals = np.ndarray(n_pts, "<f", raw, 0x84, 8).astype(np.float64)
        analogs[f"ANALOG:{i}"] = (times, vals, label or f"CHRO{i}")
    return analogs


def read_waters_raw(raw_dir: str) -> RawSampleData:
    """Read a Waters MassLynx .raw directory into a RawSampleData object."""
    if not os.path.isdir(raw_dir):
        raise FileNotFoundError(f"RAW directory not found: {raw_dir}")

    base = os.path.basename(os.path.normpath(raw_dir))
    name = base[:-4] if base.lower().endswith(".raw") else base

    header = parse_header_txt(raw_dir)
    polarities = _parse_polarities(raw_dir)
    calibs = _parse_calibrations(header)
    func_types, parents_all, daughters_all = _parse_functns_inf(raw_dir)

    funcdat_files = sorted(
        fn for fn in os.listdir(raw_dir)
        if re.match(r"^_FUNC\d{3}\.DAT$", fn, re.IGNORECASE)
    )

    functions: Dict[int, FunctionData] = {}
    for idx_in_list, dat_fn in enumerate(funcdat_files):
        m = re.match(r"^_FUNC(\d{3})\.DAT$", dat_fn, re.IGNORECASE)
        if not m:
            continue
        fidx = int(m.group(1))
        dat_path = os.path.join(raw_dir, dat_fn)
        idx_path = _find_file(raw_dir, f"_FUNC{fidx:03d}.IDX")
        if not idx_path:
            continue

        times, pair_counts, bpp = _parse_func_idx(idx_path, dat_path)
        if bpp not in (2, 4, 6, 8):
            continue

        pol = polarities[idx_in_list] if idx_in_list < len(polarities) else ""
        ftype = func_types[idx_in_list] if idx_in_list < len(func_types) else -1

        if bpp in (2, 4):
            # MRM / SIR fixed-channel matrix
            if idx_in_list < parents_all.shape[0]:
                p_row = parents_all[idx_in_list]
                d_row = daughters_all[idx_in_list]
                valid = p_row != 0.0
                p_mzs = p_row[valid].astype(np.float64)
                d_mzs = d_row[valid].astype(np.float64)
            else:
                n_ch = int(pair_counts[pair_counts > 0][0]) if np.any(pair_counts > 0) else 1
                p_mzs = np.zeros(n_ch, dtype=np.float64)
                d_mzs = np.zeros(n_ch, dtype=np.float64)

            n_ch = len(p_mzs)
            ints = _decode_dat2(dat_path, pair_counts, n_ch) if bpp == 2 else _decode_dat4(dat_path, pair_counts, n_ch)
            cmp_names = _parse_cmp_names(raw_dir, fidx, ints.shape[1])
            tic = np.sum(ints, axis=1) if ints.size > 0 else np.zeros_like(times)

            functions[fidx] = FunctionData(
                func_index=fidx,
                func_type=ftype,
                polarity=pol,
                bytes_per_pair=bpp,
                times=times,
                is_scan=False,
                parent_mzs=p_mzs,
                daughter_mzs=d_mzs,
                compound_names=cmp_names,
                intensities=ints,
                tic=tic,
            )
        else:
            # 6-byte or 8-byte Full Scan
            calib = calibs.get(fidx)
            if bpp == 6:
                scan_mzs, scan_ints = _decode_dat6(dat_path, pair_counts, calib)
            else:
                scan_mzs, scan_ints = _decode_dat8(dat_path, pair_counts, calib)

            # Compute TIC per scan
            ends = np.cumsum(pair_counts)
            starts = np.empty_like(ends)
            starts[0] = 0
            starts[1:] = ends[:-1]
            if scan_ints.size > 0:
                cs = np.concatenate(([0.0], np.cumsum(scan_ints)))
                tic = cs[ends] - cs[starts]
            else:
                tic = np.zeros_like(times)

            functions[fidx] = FunctionData(
                func_index=fidx,
                func_type=ftype,
                polarity=pol,
                bytes_per_pair=bpp,
                times=times,
                is_scan=True,
                pair_counts=pair_counts,
                scan_mzs=scan_mzs,
                scan_ints=scan_ints,
                tic=tic,
            )

    analogs = _parse_analogs(raw_dir)
    return RawSampleData(path=raw_dir, name=name, header=header, functions=functions, analogs=analogs)
