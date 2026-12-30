"""
PyWebView JS <-> Python bridge for WatersMassQuant.

Exposes a clean, JSON-serializable API to the modern HTML5/Canvas frontend while
reusing the battle-tested Waters RAW, SPL, integration, and Excel export core.
"""
from __future__ import annotations

import datetime
import os
import subprocess
import sys
from typing import Any, Dict, List, Optional, Set, Tuple

import numpy as np
import webview

from core.exporter import export_results_excel
from core.integrator import (
    IntegrationParams,
    PeakResult,
    apply_smoothing,
    integrate_chromatogram,
    smooth_label,
    suggest_rt_window,
)
from core.spl_parser import (
    SequenceRow,
    SequenceTable,
    build_sequence_from_raw_folder,
    load_sequence_file,
    match_sequence_with_raws,
    scan_raw_folder,
)
from core.waters_raw import ChannelInfo, RawSampleData, read_waters_raw


class QuantApi:
    """Backend controller bound to window.pywebview.api."""

    def __init__(self) -> None:
        self._window: Optional[webview.Window] = None
        self.spl_path: str = ""
        self.raw_root: str = ""
        self.base_seq: Optional[SequenceTable] = None
        self.matched_seq: Optional[SequenceTable] = None
        self.match_stats: Dict[str, int] = {}
        self.raw_cache: Dict[str, RawSampleData] = {}
        self.channels: List[ChannelInfo] = []
        self.checked_channel_keys: Set[str] = set()
        self.channel_params: Dict[str, IntegrationParams] = {}
        self.manual_bounds: Dict[Tuple[int, str], Tuple[float, float]] = {}
        self.results: Dict[Tuple[int, str], PeakResult] = {}
        self.include_unlisted: bool = False
        self.match_col: str = ""
        self.lang: str = "zh"

    def attach_window(self, window: webview.Window) -> None:
        self._window = window

    def set_language(self, lang: str) -> Dict[str, Any]:
        self.lang = "en" if str(lang).lower().startswith("en") else "zh"
        if self._window is not None:
            try:
                title = (
                    "WatersMassQuant — MassLynx Batch Peak Integration"
                    if self.lang == "en"
                    else "Waters MassLynx 批量积分工作站 (WatersMassQuant)"
                )
                self._window.set_title(title)
            except Exception:
                pass
        return {"ok": True, "lang": self.lang, "state": self._build_state_payload()}

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    def _clear_project_data(self) -> None:
        self.raw_cache.clear()
        self.channels.clear()
        self.checked_channel_keys.clear()
        self.channel_params.clear()
        self.manual_bounds.clear()
        self.results.clear()

    def _get_channel(self, key: str) -> Optional[ChannelInfo]:
        for ch in self.channels:
            if ch.key == key:
                return ch
        return None

    def _serialize_params(self, p: IntegrationParams) -> Dict[str, Any]:
        return {
            "mode": p.mode,
            "rt_start": round(float(p.rt_start), 4),
            "rt_end": round(float(p.rt_end), 4),
            "smooth_method": p.smooth_method,
            "smooth_window": int(p.smooth_window),
            "smooth_label": smooth_label(p, lang=self.lang),
            "subtract_baseline": bool(p.subtract_baseline),
            "area_unit": p.area_unit,
        }

    def _serialize_channel(self, ch: ChannelInfo) -> Dict[str, Any]:
        p = self.channel_params.setdefault(ch.key, IntegrationParams())
        return {
            "key": ch.key,
            "label": ch.label,
            "func_index": ch.func_index,
            "kind": ch.kind,
            "polarity": ch.polarity,
            "parent_mz": round(float(ch.parent_mz), 4),
            "daughter_mz": round(float(ch.daughter_mz), 4),
            "mz_tol": float(ch.mz_tol),
            "compound_name": ch.compound_name,
            "max_intensity": float(ch.max_intensity),
            "checked": ch.key in self.checked_channel_keys,
            "params": self._serialize_params(p),
        }

    def _serialize_row(self, row: SequenceRow) -> Dict[str, Any]:
        res_map: Dict[str, Any] = {}
        for ch in self.channels:
            if ch.key in self.checked_channel_keys or (row.row_index, ch.key) in self.results:
                res = self.results.get((row.row_index, ch.key))
                if res is not None:
                    res_map[ch.key] = {
                        "area": round(float(res.area), 3),
                        "height": round(float(res.height), 1),
                        "apex_rt": round(float(res.apex_rt), 3),
                        "start_rt": round(float(res.start_rt), 3),
                        "end_rt": round(float(res.end_rt), 3),
                        "is_manual": bool(res.is_manual),
                        "found": bool(res.found),
                    }
        status_code = "matched" if row.match_status == "已匹配" else (
            "unmatched" if row.match_status == "未找到RAW" else "unlisted"
        )
        return {
            "row_index": row.row_index,
            "fields": {k: ("" if v is None else v) for k, v in row.fields.items()},
            "raw_name": row.raw_name,
            "has_raw": row.raw_path is not None,
            "match_status": row.match_status,
            "status_code": status_code,
            "sample_label": row.sample_label,
            "results": res_map,
        }

    def _serialize_functions(self) -> List[Dict[str, Any]]:
        if not self.raw_cache:
            return []
        sample = next(iter(self.raw_cache.values()))
        out = []
        for fidx, fd in sorted(sample.functions.items()):
            pol = f"ES{fd.polarity}" if fd.polarity in ("+", "-") else ""
            kind_txt = "Full Scan" if fd.is_scan else "MRM/SIR"
            out.append({
                "func_index": fidx,
                "label": f"Function {fidx} ({pol} {kind_txt})".strip(),
                "is_scan": fd.is_scan,
            })
        return out

    def _build_state_payload(self, active_channel_key: Optional[str] = None, best_row_index: Optional[int] = None) -> Dict[str, Any]:
        seq_cols = self.matched_seq.columns if self.matched_seq else []
        rows = [self._serialize_row(r) for r in self.matched_seq.rows] if self.matched_seq else []
        return {
            "spl_path": self.spl_path,
            "raw_root": self.raw_root,
            "match_col": self.match_col,
            "include_unlisted": self.include_unlisted,
            "match_stats": self.match_stats,
            "seq_columns": seq_cols,
            "rows": rows,
            "channels": [self._serialize_channel(c) for c in self.channels],
            "functions": self._serialize_functions(),
            "active_channel_key": active_channel_key,
            "best_row_index": best_row_index,
        }

    def _build_default_params(self, ch: ChannelInfo) -> IntegrationParams:
        best_t = np.array([], dtype=np.float64)
        best_y = np.array([], dtype=np.float64)
        best_max = -1.0
        if self.matched_seq is not None:
            for r in self.matched_seq.rows:
                if r.raw_path and r.raw_path in self.raw_cache:
                    t, y = self.raw_cache[r.raw_path].get_chromatogram(ch)
                    if y.size > 0:
                        m = float(np.max(y))
                        if m > best_max:
                            best_max = m
                            best_t, best_y = t, y
        if best_t.size >= 5:
            rs, re_, _ = suggest_rt_window(best_t, best_y)
            return IntegrationParams(mode="auto_peak", rt_start=rs, rt_end=re_, smooth_method="none", smooth_window=0, subtract_baseline=True)
        return IntegrationParams(mode="auto_peak", rt_start=0.0, rt_end=5.0, smooth_method="none", smooth_window=0, subtract_baseline=True)

    def _integrate_channel(self, ch: ChannelInfo) -> None:
        if self.matched_seq is None:
            return
        params = self.channel_params.setdefault(ch.key, IntegrationParams())
        for r in self.matched_seq.rows:
            if not r.raw_path or r.raw_path not in self.raw_cache:
                continue
            t, y = self.raw_cache[r.raw_path].get_chromatogram(ch)
            mb = self.manual_bounds.get((r.row_index, ch.key))
            self.results[(r.row_index, ch.key)] = integrate_chromatogram(t, y, params, manual_bounds=mb)

    def _perform_match_and_load(self) -> Dict[str, Any]:
        if not self.raw_root:
            self.matched_seq = self.base_seq
            self.match_stats = {
                "seq_total": len(self.base_seq.rows) if self.base_seq else 0,
                "raw_total": 0,
                "matched": 0,
                "unmatched": len(self.base_seq.rows) if self.base_seq else 0,
                "unlisted_raws": 0,
            }
            return {"ok": True, "state": self._build_state_payload()}

        if self.base_seq is None:
            seq = build_sequence_from_raw_folder(self.raw_root)
            if not seq.rows:
                return {"ok": False, "error": "所选文件夹中未找到任何 Waters .raw 数据目录。"}
            self.matched_seq = seq
            self.match_col = seq.file_name_col
            self.match_stats = {
                "seq_total": len(seq.rows),
                "raw_total": len(seq.rows),
                "matched": len(seq.rows),
                "unmatched": 0,
                "unlisted_raws": 0,
            }
        else:
            fn_col = self.match_col or self.base_seq.file_name_col
            self.match_col = fn_col
            matched, stats = match_sequence_with_raws(
                self.base_seq,
                self.raw_root,
                file_name_col=fn_col,
                include_unlisted_raws=self.include_unlisted,
            )
            self.matched_seq = matched
            self.match_stats = stats

        self.results.clear()
        self.manual_bounds.clear()

        paths = [r.raw_path for r in self.matched_seq.rows if r.raw_path]
        errors: List[str] = []
        for p in paths:
            if p not in self.raw_cache:
                try:
                    self.raw_cache[p] = read_waters_raw(p)
                except Exception as exc:
                    errors.append(f"{os.path.basename(p)}: {exc}")

        # Discover union of channels & batch-wide max signal
        old_xics = [c for c in self.channels if c.kind == "XIC"]
        ch_map: Dict[str, ChannelInfo] = {}
        ch_order: List[str] = []
        for p in paths:
            raw = self.raw_cache.get(p)
            if raw is None:
                continue
            for ch in raw.list_channels():
                if ch.key not in ch_map:
                    ch_map[ch.key] = ch
                    ch_order.append(ch.key)
                else:
                    if ch.max_intensity > ch_map[ch.key].max_intensity:
                        ch_map[ch.key].max_intensity = ch.max_intensity
                    if not ch_map[ch.key].compound_name and ch.compound_name:
                        ch_map[ch.key].compound_name = ch.compound_name
                        ch_map[ch.key].label = ch.label

        self.channels = [ch_map[k] for k in ch_order] + old_xics

        for ch in self.channels:
            if ch.key not in self.channel_params:
                self.channel_params[ch.key] = self._build_default_params(ch)

        if not self.checked_channel_keys:
            non_tic = [c for c in self.channels if c.kind in ("MRM", "SIR", "XIC")]
            if non_tic:
                top_max = max(c.max_intensity for c in non_tic)
                thresh = max(top_max * 0.05, 500.0)
                sel = [c.key for c in non_tic if c.max_intensity >= thresh]
                if not sel:
                    sel = [max(non_tic, key=lambda c: c.max_intensity).key]
                self.checked_channel_keys = set(sel)
            elif self.channels:
                self.checked_channel_keys = {self.channels[0].key}

        # Integrate all checked channels immediately
        for ch in self.channels:
            if ch.key in self.checked_channel_keys:
                self._integrate_channel(ch)

        # Pick strongest checked channel & strongest sample row as initial view
        active_key = None
        checked_chs = [c for c in self.channels if c.key in self.checked_channel_keys]
        if checked_chs:
            active_key = max(checked_chs, key=lambda c: c.max_intensity).key
        elif self.channels:
            active_key = self.channels[0].key

        best_row_idx = None
        if active_key and self.matched_seq:
            best_area = -1.0
            for r in self.matched_seq.rows:
                res = self.results.get((r.row_index, active_key))
                if res and res.area > best_area:
                    best_area = res.area
                    best_row_idx = r.row_index
            if best_row_idx is None:
                first_m = next((r.row_index for r in self.matched_seq.rows if r.raw_path), None)
                best_row_idx = first_m

        return {
            "ok": True,
            "warnings": errors[:5],
            "state": self._build_state_payload(active_channel_key=active_key, best_row_index=best_row_idx),
        }

    # ------------------------------------------------------------------
    # Public API methods exposed to JS
    # ------------------------------------------------------------------

    def get_initial_state(self) -> Dict[str, Any]:
        return {"ok": True, "state": self._build_state_payload()}

    def pick_sequence_file(self) -> Dict[str, Any]:
        if self._window is None:
            return {"ok": False, "error": "窗口未初始化"}
        init_dir = os.path.dirname(self.spl_path) if self.spl_path else (self.raw_root or os.path.expanduser("~/Desktop"))
        dlg_type = getattr(webview, "FileDialog", None)
        mode = dlg_type.OPEN if dlg_type is not None else webview.OPEN_DIALOG
        if self.lang == "en":
            ftypes = (
                "Sequence Files (*.spl;*.SPL;*.xlsx;*.xlsm;*.csv;*.tsv;*.txt)",
                "MassLynx Sequence (*.spl;*.SPL)",
                "Excel Sequence (*.xlsx;*.xlsm)",
                "CSV and Text (*.csv;*.tsv;*.txt)",
                "All Files (*.*)",
            )
        else:
            ftypes = (
                "序列表文件 (*.spl;*.SPL;*.xlsx;*.xlsm;*.csv;*.tsv;*.txt)",
                "MassLynx 序列表 (*.spl;*.SPL)",
                "Excel 序列表 (*.xlsx;*.xlsm)",
                "CSV 与文本 (*.csv;*.tsv;*.txt)",
                "所有文件 (*.*)",
            )
        result = self._window.create_file_dialog(
            mode,
            directory=init_dir,
            allow_multiple=False,
            file_types=ftypes,
        )
        if not result:
            return {"ok": True, "cancelled": True}
        path = result[0] if isinstance(result, (list, tuple)) else str(result)
        return self.load_sequence_from_path(path)

    def load_sequence_from_path(self, path: str) -> Dict[str, Any]:
        try:
            seq = load_sequence_file(path)
        except Exception as exc:
            return {"ok": False, "error": f"读取序列表失败：{exc}"}

        self.spl_path = path
        self.base_seq = seq
        self.match_col = seq.file_name_col

        # Smart auto-detect companion RAW folder
        spl_dir = os.path.dirname(path)
        detected = ""
        if scan_raw_folder(spl_dir):
            detected = spl_dir
        else:
            pro_data = os.path.join(os.path.dirname(spl_dir), "Data")
            if os.path.isdir(pro_data) and scan_raw_folder(pro_data):
                detected = pro_data
        if detected and detected != self.raw_root:
            self._clear_project_data()
            self.raw_root = detected

        return self._perform_match_and_load()

    def pick_raw_folder(self) -> Dict[str, Any]:
        if self._window is None:
            return {"ok": False, "error": "窗口未初始化"}
        init_dir = self.raw_root or (os.path.dirname(self.spl_path) if self.spl_path else os.path.expanduser("~/Desktop"))
        dlg_type = getattr(webview, "FileDialog", None)
        mode = dlg_type.FOLDER if dlg_type is not None else webview.FOLDER_DIALOG
        result = self._window.create_file_dialog(mode, directory=init_dir)
        if not result:
            return {"ok": True, "cancelled": True}
        folder = result[0] if isinstance(result, (list, tuple)) else str(result)
        return self.load_raw_folder_from_path(folder)

    def load_raw_folder_from_path(self, folder: str) -> Dict[str, Any]:
        if not os.path.isdir(folder):
            return {"ok": False, "error": f"目录不存在：{folder}"}
        if folder != self.raw_root:
            self._clear_project_data()
        self.raw_root = folder

        # Auto-pick single .SPL inside folder if sequence not loaded yet
        if self.base_seq is None:
            spls = [f for f in os.listdir(folder) if f.lower().endswith(".spl")]
            if len(spls) == 1:
                auto_spl = os.path.join(folder, spls[0])
                try:
                    self.base_seq = load_sequence_file(auto_spl)
                    self.spl_path = auto_spl
                    self.match_col = self.base_seq.file_name_col
                except Exception:
                    self.base_seq = None

        return self._perform_match_and_load()

    def rematch(self, match_col: str, include_unlisted: bool) -> Dict[str, Any]:
        self.match_col = match_col
        self.include_unlisted = bool(include_unlisted)
        return self._perform_match_and_load()

    def toggle_channel(self, key: str, checked: bool) -> Dict[str, Any]:
        if checked:
            self.checked_channel_keys.add(key)
            ch = self._get_channel(key)
            if ch:
                self._integrate_channel(ch)
        else:
            self.checked_channel_keys.discard(key)
        return {"ok": True, "state": self._build_state_payload(active_channel_key=key)}

    def check_high_signal_channels(self) -> Dict[str, Any]:
        non_tic = [c for c in self.channels if c.kind in ("MRM", "SIR", "XIC")]
        if not non_tic:
            return {"ok": True, "state": self._build_state_payload()}
        top_max = max(c.max_intensity for c in non_tic)
        thresh = max(top_max * 0.05, 500.0)
        sel = [c.key for c in non_tic if c.max_intensity >= thresh]
        if not sel:
            sel = [max(non_tic, key=lambda c: c.max_intensity).key]
        self.checked_channel_keys = set(sel)
        for ch in self.channels:
            if ch.key in self.checked_channel_keys:
                self._integrate_channel(ch)
        return {"ok": True, "state": self._build_state_payload()}

    def uncheck_all_channels(self) -> Dict[str, Any]:
        self.checked_channel_keys.clear()
        return {"ok": True, "state": self._build_state_payload()}

    def rename_channel(self, key: str, alias: str) -> Dict[str, Any]:
        ch = self._get_channel(key)
        if not ch:
            return {"ok": False, "error": "通道不存在"}
        alias = str(alias or "").strip()
        ch.compound_name = alias
        prefix = f"F{ch.func_index} {ch.polarity}".strip() if ch.func_index > 0 else "Analog"
        if ch.kind == "MRM":
            base = f"[{prefix}] {ch.parent_mz:.2f} → {ch.daughter_mz:.2f}"
        elif ch.kind == "SIR":
            base = f"[{prefix}] SIR {ch.parent_mz:.2f}"
        elif ch.kind == "XIC":
            base = f"[F{ch.func_index} XIC] {ch.parent_mz:.2f} ± {ch.mz_tol:g} Da"
        elif ch.kind == "TIC":
            base = f"[{prefix}] TIC (总离子流)"
        else:
            base = ch.label.split(" (", 1)[0]
        ch.label = f"{base} ({alias})" if alias else base
        return {"ok": True, "state": self._build_state_payload(active_channel_key=key)}

    def add_xic_channel(self, func_index: int, target_mz: float, mz_tol: float, name: str = "") -> Dict[str, Any]:
        if not self.raw_cache:
            return {"ok": False, "error": "请先加载 RawData 文件夹"}
        try:
            fidx = int(func_index)
            mz = float(target_mz)
            tol = float(mz_tol)
            if mz <= 0 or tol <= 0:
                raise ValueError
        except ValueError:
            return {"ok": False, "error": "请输入有效的正数 m/z 与质量容差"}

        cname = str(name or "").strip()
        key = f"XIC:F{fidx}:{mz:.4f}±{tol:.4f}"
        label = f"[F{fidx} XIC] {mz:.2f} ± {tol:g} Da" + (f" ({cname})" if cname else "")
        ch = ChannelInfo(
            key=key,
            label=label,
            func_index=fidx,
            channel_index=-2,
            kind="XIC",
            parent_mz=mz,
            mz_tol=tol,
            compound_name=cname,
        )
        max_i = 0.0
        for raw in self.raw_cache.values():
            _, y = raw.get_chromatogram(ch)
            if y.size > 0:
                max_i = max(max_i, float(np.max(y)))
        ch.max_intensity = max_i
        self.channels = [c for c in self.channels if c.key != ch.key] + [ch]
        self.channel_params[ch.key] = self._build_default_params(ch)
        self.checked_channel_keys.add(ch.key)
        self._integrate_channel(ch)
        return {"ok": True, "state": self._build_state_payload(active_channel_key=ch.key)}

    def update_channel_params(self, key: str, params_dict: Dict[str, Any]) -> Dict[str, Any]:
        ch = self._get_channel(key)
        if not ch:
            return {"ok": False, "error": "通道不存在"}
        try:
            rt_s = float(params_dict.get("rt_start", 0.0))
            rt_e = float(params_dict.get("rt_end", 5.0))
        except (TypeError, ValueError):
            return {"ok": False, "error": "RT 窗口数值无效"}

        p = IntegrationParams(
            mode=str(params_dict.get("mode", "auto_peak")),
            rt_start=min(rt_s, rt_e),
            rt_end=max(rt_s, rt_e),
            smooth_method=str(params_dict.get("smooth_method", "none")),
            smooth_window=int(params_dict.get("smooth_window", 0)),
            subtract_baseline=bool(params_dict.get("subtract_baseline", True)),
            area_unit=str(params_dict.get("area_unit", "min")),
        )
        self.channel_params[key] = p
        self._integrate_channel(ch)
        return {"ok": True, "state": self._build_state_payload(active_channel_key=key)}

    def auto_suggest_window(self, key: str) -> Dict[str, Any]:
        ch = self._get_channel(key)
        if not ch:
            return {"ok": False, "error": "通道不存在"}
        suggested = self._build_default_params(ch)
        cur = self.channel_params.get(key, IntegrationParams())
        cur.rt_start = suggested.rt_start
        cur.rt_end = suggested.rt_end
        self.channel_params[key] = cur
        self._integrate_channel(ch)
        return {"ok": True, "state": self._build_state_payload(active_channel_key=key)}

    def batch_integrate_all(self) -> Dict[str, Any]:
        if self.matched_seq is None:
            return {"ok": False, "error": "请先加载序列表与 RawData 文件夹"}
        targets = [c for c in self.channels if c.key in self.checked_channel_keys]
        if not targets:
            return {"ok": False, "error": "请先勾选至少一个通道"}
        for ch in targets:
            self._integrate_channel(ch)
        return {"ok": True, "state": self._build_state_payload()}

    def get_chromatogram_data(self, row_indices: List[int], channel_key: str, overlay: bool = False) -> Dict[str, Any]:
        ch = self._get_channel(channel_key)
        if not ch or self.matched_seq is None:
            return {"ok": False, "error": "无可用通道或序列表"}
        row_map = {r.row_index: r for r in self.matched_seq.rows}
        rows = [row_map[i] for i in row_indices if i in row_map and row_map[i].raw_path in self.raw_cache]
        if not rows:
            return {"ok": True, "empty": True, "message": "所选序列表行未匹配到 RAW 文件"}

        params = self.channel_params.setdefault(channel_key, IntegrationParams())
        is_smoothed = (params.smooth_method == "savgol" and params.smooth_window >= 5) or (
            params.smooth_method == "gaussian" and params.smooth_window > 0
        )

        if overlay and len(rows) > 1:
            traces = []
            for r in rows[:12]:
                t, y_raw = self.raw_cache[r.raw_path].get_chromatogram(ch)
                if t.size == 0:
                    continue
                y_eval = apply_smoothing(y_raw, params) if is_smoothed else y_raw
                traces.append({
                    "row_index": r.row_index,
                    "sample_label": r.sample_label,
                    "raw_name": r.raw_name,
                    "t": np.round(t, 4).tolist(),
                    "y": np.round(y_eval, 2).tolist(),
                })
            return {
                "ok": True,
                "overlay": True,
                "channel": self._serialize_channel(ch),
                "params": self._serialize_params(params),
                "smoothed": is_smoothed,
                "traces": traces,
            }

        r = rows[0]
        t, y_raw = self.raw_cache[r.raw_path].get_chromatogram(ch)
        if t.size == 0:
            return {"ok": True, "empty": True, "message": f"{r.raw_name} 中没有 {ch.label} 数据"}

        y_eval = apply_smoothing(y_raw, params) if is_smoothed else y_raw
        res = self.results.get((r.row_index, ch.key))
        if res is None:
            mb = self.manual_bounds.get((r.row_index, ch.key))
            res = integrate_chromatogram(t, y_raw, params, manual_bounds=mb)
            self.results[(r.row_index, ch.key)] = res

        return {
            "ok": True,
            "overlay": False,
            "row_index": r.row_index,
            "sample_label": r.sample_label,
            "raw_name": r.raw_name,
            "channel": self._serialize_channel(ch),
            "params": self._serialize_params(params),
            "smoothed": is_smoothed,
            "t": np.round(t, 4).tolist(),
            "y_raw": np.round(y_raw, 2).tolist(),
            "y_smooth": np.round(y_eval, 2).tolist(),
            "result": {
                "area": round(float(res.area), 3),
                "height": round(float(res.height), 1),
                "apex_rt": round(float(res.apex_rt), 3),
                "start_rt": round(float(res.start_rt), 3),
                "end_rt": round(float(res.end_rt), 3),
                "baseline_start": round(float(res.baseline_start), 2),
                "baseline_end": round(float(res.baseline_end), 2),
                "n_points": int(res.n_points),
                "is_manual": bool(res.is_manual),
                "found": bool(res.found),
            },
        }

    def set_manual_bounds(self, row_index: int, channel_key: str, start_rt: float, end_rt: float) -> Dict[str, Any]:
        ch = self._get_channel(channel_key)
        if not ch or self.matched_seq is None:
            return {"ok": False, "error": "通道或序列表未加载"}
        row = next((r for r in self.matched_seq.rows if r.row_index == row_index), None)
        if not row or not row.raw_path or row.raw_path not in self.raw_cache:
            return {"ok": False, "error": "样品未匹配到 RAW"}

        lo, hi = round(min(float(start_rt), float(end_rt)), 4), round(max(float(start_rt), float(end_rt)), 4)
        self.manual_bounds[(row_index, channel_key)] = (lo, hi)
        t, y = self.raw_cache[row.raw_path].get_chromatogram(ch)
        params = self.channel_params.setdefault(channel_key, IntegrationParams())
        self.results[(row_index, channel_key)] = integrate_chromatogram(t, y, params, manual_bounds=(lo, hi))
        return {
            "ok": True,
            "state": self._build_state_payload(active_channel_key=channel_key),
            "plot": self.get_chromatogram_data([row_index], channel_key, overlay=False),
        }

    def apply_bounds_to_all(self, row_index: int, channel_key: str) -> Dict[str, Any]:
        ch = self._get_channel(channel_key)
        if not ch:
            return {"ok": False, "error": "通道不存在"}
        res = self.results.get((row_index, channel_key))
        if not res or not res.found:
            return {"ok": False, "error": "当前针没有有效的积分区间"}
        p = self.channel_params.setdefault(channel_key, IntegrationParams())
        p.mode = "fixed_window"
        p.rt_start = round(float(res.start_rt), 4)
        p.rt_end = round(float(res.end_rt), 4)
        self.manual_bounds = {k: v for k, v in self.manual_bounds.items() if k[1] != channel_key}
        self._integrate_channel(ch)
        return {
            "ok": True,
            "state": self._build_state_payload(active_channel_key=channel_key),
            "plot": self.get_chromatogram_data([row_index], channel_key, overlay=False),
        }

    def reset_manual_bounds(self, row_indices: List[int], channel_key: str) -> Dict[str, Any]:
        ch = self._get_channel(channel_key)
        if not ch or self.matched_seq is None:
            return {"ok": False, "error": "通道不存在"}
        params = self.channel_params.setdefault(channel_key, IntegrationParams())
        row_map = {r.row_index: r for r in self.matched_seq.rows}
        for idx in row_indices:
            self.manual_bounds.pop((idx, channel_key), None)
            r = row_map.get(idx)
            if r and r.raw_path and r.raw_path in self.raw_cache:
                t, y = self.raw_cache[r.raw_path].get_chromatogram(ch)
                self.results[(idx, channel_key)] = integrate_chromatogram(t, y, params)
        first_idx = row_indices[0] if row_indices else 1
        return {
            "ok": True,
            "state": self._build_state_payload(active_channel_key=channel_key),
            "plot": self.get_chromatogram_data([first_idx], channel_key, overlay=False),
        }

    def clear_all_manual_bounds(self, channel_key: str) -> Dict[str, Any]:
        ch = self._get_channel(channel_key)
        if not ch:
            return {"ok": False, "error": "通道不存在"}
        self.manual_bounds = {k: v for k, v in self.manual_bounds.items() if k[1] != channel_key}
        self._integrate_channel(ch)
        return {"ok": True, "state": self._build_state_payload(active_channel_key=channel_key)}

    def export_excel(self) -> Dict[str, Any]:
        if self._window is None:
            return {"ok": False, "error": "窗口未初始化"}
        if self.matched_seq is None:
            return {"ok": False, "error": "请先加载序列表与 RawData 文件夹"}
        sel_chs = [c for c in self.channels if c.key in self.checked_channel_keys]
        if not sel_chs:
            return {"ok": False, "error": "请先在左侧勾选至少一个通道"}

        for ch in sel_chs:
            self._integrate_channel(ch)

        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        default_dir = self.raw_root or (os.path.dirname(self.spl_path) if self.spl_path else os.path.expanduser("~/Desktop"))
        default_name = (
            f"PeakAreas_{stamp}.xlsx" if self.lang == "en" else f"峰面积批量导出_{stamp}.xlsx"
        )

        dlg_type = getattr(webview, "FileDialog", None)
        mode = dlg_type.SAVE if dlg_type is not None else webview.SAVE_DIALOG
        save_ftypes = ("Excel Workbook (*.xlsx)",) if self.lang == "en" else ("Excel 工作簿 (*.xlsx)",)
        result = self._window.create_file_dialog(
            mode,
            directory=default_dir,
            save_filename=default_name,
            file_types=save_ftypes,
        )
        if not result:
            return {"ok": True, "cancelled": True}
        out_path = result[0] if isinstance(result, (list, tuple)) else str(result)
        if not out_path.lower().endswith(".xlsx"):
            out_path += ".xlsx"

        try:
            export_results_excel(
                out_path=out_path,
                seq=self.matched_seq,
                raw_root=self.raw_root,
                selected_channels=sel_chs,
                channel_params=self.channel_params,
                results=self.results,
                lang=self.lang,
            )
        except PermissionError:
            err_msg = (
                f"Target Excel file is currently open in another program. Please close it and retry:\n{out_path}"
                if self.lang == "en"
                else f"目标 Excel 正被打开占用，请关闭后重试：\n{out_path}"
            )
            return {"ok": False, "error": err_msg}
        except Exception as exc:
            err_msg = f"Export failed: {exc}" if self.lang == "en" else f"导出失败：{exc}"
            return {"ok": False, "error": err_msg}

        return {"ok": True, "path": out_path}

    def open_path(self, path: str) -> Dict[str, Any]:
        try:
            if os.path.exists(path):
                os.startfile(path)  # type: ignore[attr-defined]
            return {"ok": True}
        except Exception as exc:
            return {"ok": False, "error": str(exc)}

    def open_folder_select(self, path: str) -> Dict[str, Any]:
        try:
            if sys.platform == "win32" and os.path.exists(path):
                subprocess.Popen(["explorer", "/select,", os.path.normpath(path)])
            return {"ok": True}
        except Exception as exc:
            return {"ok": False, "error": str(exc)}
