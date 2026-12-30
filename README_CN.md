<div align="center">

<img src="docs/logo.svg" alt="WatersMassQuant Logo" width="88" height="88" />

# WatersMassQuant — Waters MassLynx 批量积分工作站

**轻量、免配置、纯离线的 Windows 桌面软件：直读 Waters MassLynx `.raw` 与原生 `.SPL` 序列表，批量提取 MRM / SIR / TIC / XIC 积分并一键导出「序列表 + 峰面积」Excel。**

[![Release](https://img.shields.io/github/v/release/meipad/WatersMassQuant?style=for-the-badge&color=0F4C75&label=%E7%AB%8B%E5%8D%B3%E4%B8%8B%E8%BD%BD)](https://github.com/meipad/WatersMassQuant/releases/latest)
[![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011-0284C7?style=for-the-badge&logo=windows)](https://github.com/meipad/WatersMassQuant/releases/latest)
[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?style=for-the-badge&logo=python&logoColor=white)](requirements.txt)
[![License](https://img.shields.io/badge/License-MIT-059669?style=for-the-badge)](LICENSE)
[![Language](https://img.shields.io/badge/%E7%95%8C%E9%9D%A2-%E7%AE%80%E4%BD%93%E4%B8%AD%E6%96%87%20%7C%20English-7C3AED?style=for-the-badge)](README.md)

<p>
  <a href="README.md">English</a> &nbsp;·&nbsp;
  <strong>简体中文</strong> &nbsp;·&nbsp;
  <a href="https://github.com/meipad/WatersMassQuant/releases/latest"><strong>⬇ 下载 Windows 独立版 .exe (v1.0.0)</strong></a>
</p>

<br/>

<img src="docs/screenshots/ui_zh.png" alt="WatersMassQuant 中文界面" width="96%" />

</div>

---

## 为什么做 WatersMassQuant？

Skyline、MZmine 等主流开源质谱软件面向成百上千个肽段或代谢物设计，日常做 **Waters Xevo TQD / SQD** 只有几个 MRM/SIR/Full-Scan 通道时，光是建方法树、配采集设置和 `msconvert` 转格式就比积分本身还费时。

**WatersMassQuant** 专为日常小批量/多通道 LC-MS 批量积分而生，彻底省去繁琐配置：

| 核心能力 | **WatersMassQuant** | Skyline | MZmine / El-MAVEN |
| :--- | :---: | :---: | :---: |
| 原生直读 Waters `.raw`（免装 MassLynx / 免官方 DLL） | ✅ 内置直读 | ⚠️ 依赖厂商库 | ⚠️ 需先转 `.mzML` |
| 原生直读 MassLynx `.SPL` 序列表并自动匹配 | ✅ 内置 Jet 4.0 解析 | ❌ 需手工整理 | ❌ 需手工整理 |
| 导入前所需配置 | **零配置（点 2 下）** | 复杂方法树与设置弹窗 | 多步骤批处理队列 |
| 曲线平滑实时对照（灰虚线原信号 + 蓝实线平滑） | ✅ SG & 高斯多档 | ⚠️ 较弱 | ⚠️ 分离视图 |
| 鼠标拖拽微调积分边界 + 一键同步到全批 | ✅ 丝滑即时 | ✅ | ✅ |
| 导出「原序列表 + 峰面积」Excel | ✅ 一键 3-Sheet `.xlsx` | 需自定义报表模板 | 特征矩阵 CSV |
| 便携单文件 Windows `.exe` | **约 32 MB 双击即用** | 需安装 | 需安装 / Java |

---

## 中英双语一键切换（`中 | EN`）

顶栏右上角一键切换 **简体中文 / English**，界面文案、色谱图坐标轴与悬浮提示、系统文件选择框以及导出的 Excel 三个工作表全部同步切换，并自动记住偏好。

<details>
<summary><strong>预览英文界面截图 (Preview English Interface)</strong></summary>
<br/>
<div align="center">
  <img src="docs/screenshots/ui_en.png" alt="WatersMassQuant English Interface" width="96%" />
</div>
</details>

---

## 核心特性

- **纯 Python 原生直读 Waters `.raw`（零外部 DLL、零 `msconvert`）**
  - **MRM / SIR**：支持 2-byte (`packed16`)、4-byte (`packed32`) 格式，自动解析 `_FUNCTNS.INF`（母离子 → 子离子）、`_FUNCxxx.CMP`（化合物名，兼容单字母与中文）、`_extern.inf`（ES+/ES- 极性）与 `_HEADER.TXT`。
  - **Full Scan 全扫描（TIC → XIC）**：支持 6-byte、8-byte 扫描数据，自动显示 TIC 并支持按 `m/z ± Da` 自定义提取 XIC 通道。
  - **模拟/紫外通道**：支持 `_CHROMS.INF` 与 `_CHROxxx.DAT`（UV/DAD/ELSD/CAD）。
- **原生直读 MassLynx `.SPL` 与 Excel/CSV 序列表**
  - 内置纯 Python **Jet 4.0** 解析器（无需安装 Microsoft Access ODBC 驱动）。
  - 选完 `.SPL` 后自动检测同目录 `.raw` 文件夹并完成精准匹配；无序列表时也可直接选 RAW 目录自动生成序列。
- **高分屏交互式色谱工作站**
  - **自动寻峰积分**（高斯包络谷底寻边，抗 TQD 峰顶喷雾抖动）与 **固定时间窗口** 梯形积分自由切换。
  - **实时平滑对比**：内置 Savitzky-Golay（`5 / 7 / 9 / 11 / 15 点`）和高斯平滑（`轻 / 中 / 强`），画布同时以**浅灰虚线画原始信号 + 蓝色实线画平滑曲线**，积分面积严格贴合平滑曲线。
  - **高效巡检操作**：悬停十字准星读数、滚轮缩放时间轴、双击切全图、左键横向拖拽改单针积分边界、一键同步边界到全批、`↑`/`↓` 键盘逐针速览、Ctrl 多选叠图、通道在线改名。
- **规范排版 3-Sheet Excel 导出**
  1. **`峰面积汇总`**：完整保留原序列表全部列 + 各勾选通道峰面积，可直接做标曲或统计。
  2. **`完整积分明细`**：包含峰面积、峰顶 RT、峰高、积分区间与自动/手动标记。
  3. **`方法与参数`**：记录导出时间、文件路径及各通道积分参数，便于科研追溯。

---

## 快速开始

### 方式一：直接下载双击运行（推荐，无需配置环境）
1. 前往 [**Releases 最新版本**](https://github.com/meipad/WatersMassQuant/releases/latest) 下载 **`WatersMassQuant.exe`**。
2. 直接双击运行即可（适用于 Windows 10 / 11，自动调用系统内置 Edge WebView2）。

### 4 步极简操作流程
1. **选择序列表**：点击「选择序列表」（支持 `.SPL` / `.xlsx` / `.csv`），同目录下若有 `.raw` 会自动匹配并完成初始自动积分。
2. **选择通道**：左侧勾选需要导出的 MRM / SIR / TIC 通道（Full Scan 可点 `+ XIC` 提取），支持在线修改通道名称。
3. **巡检与微调**：按 `↑`/`↓` 逐针查看峰形，可切换 SG / 高斯平滑，若单针起止点需要微调，直接在图上按住左键拖拽即可。
4. **导出 Excel**：点击右上角「导出 Excel」，一键生成专业排版的 `.xlsx` 工作簿。

---

## 从源码运行与自行打包

```bash
git clone https://github.com/meipad/WatersMassQuant.git
cd WatersMassQuant
pip install -r requirements.txt

# 运行程序
python main.py
```

自行打包单文件 `.exe`：

```bash
pip install pyinstaller pillow
python build_exe.py
# 输出文件：dist/WatersMassQuant.exe（约 32 MB）
```

运行测试：

```bash
# 运行内置合成单元测试（积分、平滑、双语 Excel 导出、过滤器校验）
python test_verify.py

# 可选：使用本地真实 Waters .raw 文件夹与 .SPL 序列表验证
python test_verify.py --raw-dir "C:\path\to\RawFolder" --spl "C:\path\to\RawFolder\1.SPL"
```

---

## 开源协议

基于 [MIT License](LICENSE) 开源，欢迎提 Issue、PR 或反馈其他 Waters 机型数据格式兼容性！
