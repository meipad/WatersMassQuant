"""
Unit and optional real-dataset verification suite for WatersMassQuant.

Usage:
    # Run self-contained synthetic tests (no external data required):
    python test_verify.py

    # Also verify against a local Waters .raw folder and optional .SPL file:
    python test_verify.py --raw-dir "C:\\path\\to\\folder" --spl "C:\\path\\to\\folder\\1.SPL"
"""
from __future__ import annotations

import argparse
import os
import sys
import tempfile

import numpy as np
import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from core.exporter import export_results_excel
from core.integrator import IntegrationParams, apply_smoothing, integrate_chromatogram, suggest_rt_window
from core.spl_parser import SequenceRow, SequenceTable
from core.waters_raw import ChannelInfo
from gui.bridge import QuantApi


def run_synthetic_tests() -> None:
    # 1. Synthetic noisy chromatographic peak: verify smoothing & integration
    rng = np.random.default_rng(42)
    t = np.linspace(0.0, 4.0, 720)
    clean_peak = 120000.0 * np.exp(-0.5 * ((t - 2.72) / 0.035) ** 2)
    noisy_peak = np.maximum(clean_peak + rng.normal(0.0, 5000.0, size=t.size) * (clean_peak > 5000), 0.0)

    rs, re_, apex = suggest_rt_window(t, noisy_peak)
    assert abs(apex - 2.72) < 0.02, f"Unexpected apex: {apex}"
    assert rs < 2.60 and re_ > 2.84, f"Window too narrow: {rs}..{re_}"

    p_raw = IntegrationParams(mode="auto_peak", rt_start=rs, rt_end=re_, smooth_method="none", smooth_window=0, subtract_baseline=True)
    res_raw = integrate_chromatogram(t, noisy_peak, p_raw)
    assert res_raw.found and res_raw.area > 8000

    p_sg = IntegrationParams(mode="auto_peak", rt_start=rs, rt_end=re_, smooth_method="savgol", smooth_window=9, subtract_baseline=True)
    y_sg = apply_smoothing(noisy_peak, p_sg)
    p_gauss = IntegrationParams(mode="auto_peak", rt_start=rs, rt_end=re_, smooth_method="gaussian", smooth_window=20, subtract_baseline=True)
    y_gauss = apply_smoothing(noisy_peak, p_gauss)

    rough_raw = float(np.sum(np.abs(np.diff(noisy_peak, n=2))))
    rough_sg = float(np.sum(np.abs(np.diff(y_sg, n=2))))
    rough_gauss = float(np.sum(np.abs(np.diff(y_gauss, n=2))))
    assert rough_sg < rough_raw * 0.65 and rough_gauss < rough_raw * 0.45
    print(f"[PASS] Synthetic peak integration & smoothing (SG roughness -{(1-rough_sg/rough_raw)*100:.1f}%, Gaussian -{(1-rough_gauss/rough_raw)*100:.1f}%)")

    # 2. Bilingual Excel export (zh and en)
    seq = SequenceTable(
        source_path="demo.SPL",
        columns=["Index", "FILE_NAME", "FILE_TEXT"],
        file_name_col="FILE_NAME",
        sample_name_col="FILE_TEXT",
        rows=[
            SequenceRow(row_index=1, fields={"Index": 1, "FILE_NAME": "sample01", "FILE_TEXT": "Std-50"}, raw_name="sample01", raw_path="sample01.raw", match_status="已匹配", sample_label="Std-50"),
            SequenceRow(row_index=2, fields={"Index": 2, "FILE_NAME": "sample02", "FILE_TEXT": "Sample-A"}, raw_name="", raw_path=None, match_status="未找到RAW", sample_label="Sample-A"),
        ],
    )
    ch = ChannelInfo(key="F2:C0", label="[F2 ES-] 412.06 → 131.02 (Bixafen)", func_index=2, channel_index=0, kind="MRM", polarity="ES-", parent_mz=412.06, daughter_mz=131.02, compound_name="Bixafen")
    results = {(1, ch.key): res_raw}

    for lang, expected_sheets in (
        ("zh", ["峰面积汇总", "完整积分明细", "方法与参数"]),
        ("en", ["Peak Area Summary", "Integration Details", "Method & Parameters"]),
    ):
        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tf:
            out_xlsx = tf.name
        try:
            export_results_excel(out_xlsx, seq, "demo_raw_dir", [ch], {ch.key: p_gauss}, results, lang=lang)
            wb = openpyxl.load_workbook(out_xlsx)
            assert wb.sheetnames == expected_sheets, f"Sheets mismatch for {lang}: {wb.sheetnames}"
            wb.close()
        finally:
            if os.path.exists(out_xlsx):
                os.remove(out_xlsx)
    print("[PASS] Bilingual Excel export (zh & en) validated!")

    # 3. Validate all pywebview file_types filters in both languages
    from webview.util import parse_file_type
    for ft in (
        "序列表文件 (*.spl;*.SPL;*.xlsx;*.xlsm;*.csv;*.tsv;*.txt)",
        "MassLynx 序列表 (*.spl;*.SPL)",
        "Excel 序列表 (*.xlsx;*.xlsm)",
        "CSV 与文本 (*.csv;*.tsv;*.txt)",
        "所有文件 (*.*)",
        "Excel 工作簿 (*.xlsx)",
        "Sequence Files (*.spl;*.SPL;*.xlsx;*.xlsm;*.csv;*.tsv;*.txt)",
        "MassLynx Sequence (*.spl;*.SPL)",
        "Excel Sequence (*.xlsx;*.xlsm)",
        "CSV and Text (*.csv;*.tsv;*.txt)",
        "All Files (*.*)",
        "Excel Workbook (*.xlsx)",
    ):
        parse_file_type(ft)
    print("[PASS] All bilingual pywebview file filters validated!")


def run_real_data_test(raw_dir: str, spl_path: str | None = None) -> None:
    api = QuantApi()
    if spl_path:
        resp = api.load_sequence_from_path(spl_path)
    else:
        resp = api.load_raw_folder_from_path(raw_dir)
    assert resp["ok"], f"Failed to load real dataset: {resp}"
    st = resp["state"]
    print(f"[PASS] Real dataset loaded: stats={st['match_stats']}, channels={len(st['channels'])}")

    # Verify switching language works cleanly on real data
    r_en = api.set_language("en")
    assert r_en["ok"] and r_en["lang"] == "en"
    r_zh = api.set_language("zh")
    assert r_zh["ok"] and r_zh["lang"] == "zh"
    print("[PASS] QuantApi bilingual language toggle validated!")


def main() -> None:
    parser = argparse.ArgumentParser(description="Verify WatersMassQuant core and bridge")
    parser.add_argument("--raw-dir", default="", help="Optional path to a local Waters .raw directory")
    parser.add_argument("--spl", default="", help="Optional path to a local .SPL sequence file")
    args = parser.parse_args()

    run_synthetic_tests()
    if args.raw_dir or args.spl:
        run_real_data_test(args.raw_dir, args.spl or None)


if __name__ == "__main__":
    main()
