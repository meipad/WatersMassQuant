<div align="center">

<img src="docs/logo.svg" alt="WatersMassQuant Logo" width="88" height="88" />

# WatersMassQuant

**Zero-config, offline desktop workstation for Waters MassLynx `.raw` & `.SPL` batch peak integration and Excel export.**

[![Release](https://img.shields.io/github/v/release/meipad/WatersMassQuant?style=for-the-badge&color=0F4C75&label=Download)](https://github.com/meipad/WatersMassQuant/releases/latest)
[![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011-0284C7?style=for-the-badge&logo=windows)](https://github.com/meipad/WatersMassQuant/releases/latest)
[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?style=for-the-badge&logo=python&logoColor=white)](requirements.txt)
[![License](https://img.shields.io/badge/License-MIT-059669?style=for-the-badge)](LICENSE)
[![Language](https://img.shields.io/badge/UI-English%20%7C%20%E4%B8%AD%E6%96%87-7C3AED?style=for-the-badge)](README_CN.md)

<p>
  <strong>English</strong> &nbsp;·&nbsp;
  <a href="README_CN.md">简体中文</a> &nbsp;·&nbsp;
  <a href="https://github.com/meipad/WatersMassQuant/releases/latest"><strong>⬇ Download Windows .exe (v1.0.0)</strong></a>
</p>

<br/>

<img src="docs/screenshots/ui_en.png" alt="WatersMassQuant English Interface" width="96%" />

</div>

---

## Why WatersMassQuant?

General-purpose mass spectrometry suites like **Skyline** or **MZmine** are built for hundreds of peptides or untargeted metabolomics cohorts. When you run routine **Waters Xevo TQD / SQD / MassLynx** batches with just a handful of MRM, SIR, or Full-Scan channels, configuring transition trees, instrument libraries, and `msconvert` pipelines often takes longer than the analysis itself.

**WatersMassQuant** eliminates every bit of friction:

| Capability | **WatersMassQuant** | Skyline | MZmine / El-MAVEN |
| :--- | :---: | :---: | :---: |
| Native Waters `.raw` reading (no vendor DLL / no MassLynx) | ✅ Built-in | ⚠️ Requires vendor libs | ⚠️ Convert to `.mzML` |
| Native MassLynx `.SPL` sequence import & auto-matching | ✅ Built-in (Jet 4.0) | ❌ Manual | ❌ Manual |
| Setup required before first chromatogram | **Zero (2 clicks)** | Heavy method & tree setup | Multi-step batch queue |
| Real-time smoothing overlay (Raw dashed + Smooth solid) | ✅ SG & Gaussian | ⚠️ Limited | ⚠️ Separate view |
| Mouse-drag manual peak boundary & one-click batch sync | ✅ Instant | ✅ | ✅ |
| Export format: `Original Sequence Columns + Peak Areas` | ✅ 1-click `.xlsx` | Custom report config | Feature matrix CSV |
| Standalone portable Windows `.exe` | **~32 MB single file** | Installer | Installer / Java |

---

## Bilingual Interface (`EN` ↔ `中文`)

Switch between **English** and **Simplified Chinese** anytime via the top-bar **`中 | EN`** toggle — updating the entire UI, chromatogram axes/tooltips, native file dialogs, and exported Excel sheets instantly.

<details>
<summary><strong>Preview Simplified Chinese Interface (点击展开中文界面截图)</strong></summary>
<br/>
<div align="center">
  <img src="docs/screenshots/ui_zh.png" alt="WatersMassQuant Chinese Interface" width="96%" />
</div>
</details>

---

## Highlights

- **Pure-Python Native Waters `.raw` Parser** — Zero vendor DLLs, zero MassLynx installation, zero `msconvert`:
  - **MRM / SIR**: 2-byte (`packed16`) and 4-byte (`packed32`) `_FUNCxxx.DAT` decoding with automatic Q1/Q3 transitions (`_FUNCTNS.INF`), compound names (`_FUNCxxx.CMP`, including single-letter & CJK names), and polarity (`_extern.inf`).
  - **Full Scan TIC → XIC**: 6-byte and 8-byte scan decoding with instant TIC display and custom `m/z ± Da` XIC channel extraction.
  - **Analog / UV**: `_CHROMS.INF` & `_CHROxxx.DAT` support (UV/DAD/ELSD/CAD).
- **Native MassLynx `.SPL` + Excel/CSV Sequence Matcher**:
  - Built-in pure-Python **Jet 4.0** parser (works on any PC without Microsoft Access Database Engine / ODBC drivers).
  - Auto-detects the `.raw` folder right next to your `.SPL`, matches every sequence row automatically, highlights missing/unlisted RAWs, and even lets you generate a sequence directly from `.raw/_HEADER.TXT` if you don't have a `.SPL`.
- **Interactive High-DPI Chromatogram Workstation**:
  - **Auto Peak Detection** (Gaussian-envelope valley finder resilient to TQD apex shot-noise) and **Fixed Time-Window** trapezoidal integration.
  - **Real-time Smoothing Comparison**: Savitzky-Golay (`5 / 7 / 9 / 11 / 15 pts`) & Gaussian (`σ = 1.2 / 2.0 / 3.0`) rendered directly over the dashed raw trace so you can inspect peak fidelity immediately.
  - **Fast Curation**: mouse hover crosshair & tooltip, scroll wheel X-zoom, double-click full view, left-drag manual peak bounds, one-click sync bounds to entire batch, `↑`/`↓` keyboard stepping through runs, and `Ctrl`-click multi-run overlay.
- **Publication/Lab-Ready 3-Sheet Excel Export**:
  1. **`Peak Area Summary`** — Preserves your exact sequence list columns + peak area for every checked channel.
  2. **`Integration Details`** — Area, apex RT, peak height, integration RT window, and Auto/Manual tag.
  3. **`Method & Parameters`** — Complete audit trail of source files, channels, smoothing, baseline, and unit settings.

---

## Quick Start

### 1. Download Portable Windows Executable (Recommended)
1. Go to [**Releases → Latest**](https://github.com/meipad/WatersMassQuant/releases/latest) and download **`WatersMassQuant.exe`**.
2. Double-click **`WatersMassQuant.exe`** to launch (Windows 10 / 11 — uses built-in Microsoft Edge WebView2, no Python installation required).

### 2. 4-Step Workflow
1. **Pick Sequence List** (`.SPL`, `.xlsx`, or `.csv`) — companion `.raw` folder in the same directory is detected and matched automatically.
2. **Select Channels** — check any MRM/SIR/TIC channels (or click **`+ XIC`** for Full-Scan), and optionally rename channels inline for clean Excel column headers.
3. **Review & Refine** — step through samples with `↑`/`↓`, toggle Savitzky-Golay or Gaussian smoothing, and drag directly on the plot if any single run needs manual bounds.
4. **Export Excel** — click **`Export Excel`** to save your styled 3-sheet `.xlsx` report.

---

## Run from Source / Build `.exe`

```bash
git clone https://github.com/meipad/WatersMassQuant.git
cd WatersMassQuant
pip install -r requirements.txt

# Launch desktop workstation
python main.py
```

Build your own single-file executable:

```bash
pip install pyinstaller pillow
python build_exe.py
# Output: dist/WatersMassQuant.exe (~32 MB)
```

Run tests:

```bash
# Built-in synthetic tests (integration, smoothing, bilingual Excel export, dialog filters)
python test_verify.py

# Optional: verify against your own local Waters .raw folder & .SPL sequence
python test_verify.py --raw-dir "C:\path\to\RawFolder" --spl "C:\path\to\RawFolder\1.SPL"
```

---

## Supported Waters Formats

| Component | File(s) Inside `.raw` / Project | Support |
| :--- | :--- | :--- |
| MRM / SIR Data | `_FUNCxxx.DAT` (2-byte `packed16`, 4-byte `packed32`) + `.IDX` | ✅ Full |
| Full-Scan MS Data | `_FUNCxxx.DAT` (6-byte, 8-byte) + `.IDX` | ✅ TIC & Custom XIC |
| Transitions & Polarity | `_FUNCTNS.INF`, `_extern.inf` | ✅ Q1 → Q3, ES+/ES- |
| Compound Names | `_FUNCxxx.CMP` | ✅ ASCII & CJK / Single-letter |
| Sample Metadata | `_HEADER.TXT` | ✅ Description, Vial, Timestamp |
| Analog / UV Channels | `_CHROMS.INF`, `_CHROxxx.DAT` | ✅ Full |
| Sequence Lists | MassLynx `.SPL` (Jet 4.0), `.xlsx`, `.csv`, `.tsv` | ✅ Pure-Python (No ODBC) |

---

## Architecture

```text
WatersMassQuant/
├── core/
│   ├── waters_raw.py     # Pure-Python Waters MassLynx .raw parser (MRM/SIR/Scan/XIC/CMP)
│   ├── spl_parser.py     # Pure-Python Jet 4.0 .SPL + Excel/CSV sequence parser & matcher
│   ├── integrator.py     # Auto-peak & fixed-window integration, SG & Gaussian smoothing
│   └── exporter.py       # Bilingual styled 3-sheet Excel (.xlsx) exporter
├── gui/
│   ├── bridge.py         # PyWebView JS <-> Python API controller
│   └── web/index.html    # Zero-CDN modern HTML5 + Retina Canvas UI (EN / 中文)
├── docs/                 # Logo & high-DPI UI screenshots
├── assets/app.ico        # Windows application icon
├── main.py               # Entry point (Windows High-DPI + Edge WebView2)
├── build_exe.py          # PyInstaller single-file build script
└── test_verify.py        # Self-contained unit & real-data verification suite
```

---

## License

Released under the [MIT License](LICENSE). Contributions, bug reports, and sample format issues are very welcome!
