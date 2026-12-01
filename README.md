# pdf2word v1.0.0 — 高保真 PDF 转 Word (`.docx`) 转换套件

[![Version](https://img.shields.io/badge/Version-v1.0.0-brightgreen.svg)](CHANGELOG.md)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-blue.svg)](https://www.python.org/downloads/)
[![DOCX](https://img.shields.io/badge/Output-.docx%20(OOXML)-2B579A.svg)](#)
[![Windows EXE](https://img.shields.io/badge/Package-Windows%20.exe-0078D6.svg)](#vs-code-运行与一键打包-exe)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

> **Windows 独立版直接下载（免安装 Python）**：
> - 直接下载 `.exe`：[PDF2Word.exe (v1.0.0, 181.28 MiB)](https://github.com/xiaolongzhu44/pdf2word/releases/download/v1.0.0/PDF2Word.exe)
> - 发布页：[GitHub Releases (v1.0.0)](https://github.com/xiaolongzhu44/pdf2word/releases/tag/v1.0.0)
> - SHA256：`38B27A47DB122AE72FA6BDD3150557CDE2CADD0E625059C748B1061480BE07C9`

> 当前版本：**v1.0.0** · 详细变更记录请参阅 [CHANGELOG.md](CHANGELOG.md)。

**pdf2word** 是一个模块化、生产级的 Python **PDF 转 Word (`.pdf` → `.docx`)** 转换套件。它以类型化的中间表示（Intermediate Representation, `DocumentIR`）为核心，提供 **命令行 (CLI)**、**零依赖桌面 GUI (Tkinter)**、**零依赖本地 Web 应用**、**Python API** 以及 **Windows 独立可执行文件 (`PDF2Word.exe`)**，兼顾中英文混排保真度、表格还原、图片提取、智能去水印与扫描件 OCR 识别。

---

## 核心功能特性

| 能力维度 | 核心特性说明 |
| :--- | :--- |
| **多引擎 PDF 解析** | 以 **PyMuPDF (`fitz`)** 为主引擎，支持 `pdfplumber` / `pypdf` 降级回退；支持加密 PDF 解密、URI 超链接提取、文字旋转角/透明度采集与文档级页眉/页脚自动识别 |
| **智能去水印引擎** | 内置多维水印识别与过滤：旋转/斜向文字水印、浅灰/半透明水印、自定义中英文关键词、跨页重复文字与图片水印、PDF 水印/印章批注以及扫描件 OCR 前图像去水印 |
| **版面与多栏分析** | 支持多栏（2 栏及以上）阅读顺序重构、智能段落合并、英文断词去连字符（de-hyphenation）、中英文混排智能拼接、对齐方式识别 |
| **标题与列表识别** | 自动识别多级标题（`Heading 1`–`Heading 4`）以及无序/有序列表（`•`、`-`、`1.`、`一、`、`（一）` 等）并映射为 Word 原生样式 |
| **结构化表格提取** | 三级策略：PyMuPDF `find_tables()` 主提取 → `pdfplumber` 备选 → 无框线对齐网格启发式检测；支持合并单元格（`rowspan` / `colspan`）、边框与单元格背景底纹 |
| **图片提取与色彩兼容** | 提取嵌入位图并合成软蒙版（`smask` Alpha 透明通道），自动将 CMYK/非常规色彩空间转换为 Word 安全兼容的 RGB PNG/JPEG，按页面尺寸等比缩放 |
| **可插拔扫描件 OCR** | 支持 `auto` / `always` / `never` 三种模式；按优先级自动探测 `rapidocr-onnxruntime` → `pytesseract` → `easyocr`，支持中英混合识别（默认 `chi_sim+eng`） |
| **原生中英字体渲染** | 生成符合 OOXML 规范的 `.docx`，显式设置 `w:eastAsia` 与 `w:ascii`/`w:hAnsi` 字体，自动映射宋体/黑体/微软雅黑/楷体/Times New Roman/Arial 等常用字体，并清洗非法 XML 控制字符 |
| **多端交互与独立打包** | 内置多线程批量转换（`ThreadPoolExecutor`）、实时进度回调与协作式取消；开箱提供 **CLI**、**Tkinter GUI**（内置一键启动网页版）、**本地 Web UI**、**Python API** 及 **VS Code 一键打包 `PDF2Word.exe`** |

---

## 快速安装

### 环境要求

- **Python 3.10 或更高版本**
- 核心依赖：`PyMuPDF>=1.23.0`、`python-docx>=1.1.0`、`Pillow>=10.0.0`

### 1. 标准安装（推荐）

在项目根目录执行可编辑安装（会自动注册 `pdf2word` 命令行入口与 `pdf2word-gui` 统一入口）：

```bash
pip install -e .
```

或仅安装 `requirements.txt` 中的核心依赖（通过 `python -m pdf2word` 运行，需确保 `src/` 在 `PYTHONPATH` 中）：

```bash
pip install -r requirements.txt
```

### 2. 安装可选扩展功能

根据需要安装 OCR、表格回退引擎、终端美化、测试或 Windows `.exe` 打包依赖：

```bash
# 安装 OCR 扩展（包含 rapidocr-onnxruntime 与 pytesseract，用于扫描件 PDF）
pip install -e ".[ocr]"

# 安装 pdfplumber（用于复杂表格备选提取）
pip install -e ".[pdfplumber]"

# 安装 rich（用于彩色终端进度条与汇总表格）
pip install -e ".[rich]"

# 安装全部运行时可选扩展（pdfplumber + ocr + rich）
pip install -e ".[all]"

# 安装开发测试依赖（pytest）与 Windows EXE 打包依赖（pyinstaller>=6.0）
pip install -e ".[dev,packaging]"
```

> **提示**：除 `rapidocr-onnxruntime`（推荐，轻量且开箱支持中英文）和 `pytesseract` 外，OCR 引擎同样支持 `easyocr`（可通过 `pip install easyocr` 按需安装）。在 PowerShell 中安装带方括号的 extras 时请保留双引号，例如 `pip install -e ".[dev,packaging]"`。

---

## 去水印功能（Watermark Removal）

`pdf2word` 内置高精度去水印引擎（`WatermarkRemover`），在版面分析与页眉/页脚识别**之前**过滤水印，避免水印污染正文字号统计或混入 Word 段落。

### 支持的水印类型

1. **旋转 / 斜向文字水印**：自动识别旋转角度 `abs(rotation) % 180°` 位于 `10°`–`170°` 的倾斜水印文字（如 45° 斜铺水印）。
2. **浅灰 / 半透明文字水印**：识别不透明度 `opacity < 0.65` 的半透明文本，以及浅灰低饱和度（`min(R,G,B) >= 185` 且通道差 `<= 30`）的大字号（`>= 22pt`）、居中提示（`>= 16pt`）或命中内置中英文水印词（如 `CONFIDENTIAL`、`DRAFT`、`SAMPLE`、`WATERMARK`、`机密`、`绝密`、`保密`、`内部资料`、`仅供参考`、`严禁外传`、`样稿`、`草稿` 等）的文字。
3. **自定义关键词水印**：支持通过自定义关键词列表精准移除指定文字（中英文均不区分大小写，支持英文逗号 `,` 或中文逗号 `，` 分隔）。
4. **跨页重复文字与图片水印**：在多页文档（`>= 2` 页）中自动统计覆盖 `>= 50%` 页面的重复内容——文字按 5% 归一化位置聚类且自动避开上下 10% 页眉/页脚安全带；图片按 `xref` 与 MD5 `content_hash` 跨页去重，同时视觉识别半透明 RGBA 叠层与大面积浅色低对比度水印图片。
5. **PDF 水印与印章批注**：检查 PyMuPDF 中的 `Watermark` 及命中水印关键词的 `Stamp` 批注并移除对应区域水印文字（对全页范围批注增加文本匹配保护，避免误删正文）。
6. **扫描件 OCR 前图像去水印**：可选开启 `watermark_clean_scanned`，在执行 OCR 前通过 Pillow 将扫描页中的浅灰/淡彩色水印像素抑制为纯白 `(255, 255, 255)`，完整保留清晰深色文字以显著提升识别率。

### 各入口使用示例

- **命令行（CLI）**：
  ```bash
  # 开启智能去水印（自动移除斜向、浅灰/半透明、跨页重复文字与图片水印）
  pdf2word draft.pdf -o clean.docx --remove-watermarks

  # 简写 -W，并指定自定义关键词与扫描件 OCR 去水印
  pdf2word scanned_draft.pdf -o clean.docx -W \
    --watermark-keywords "机密,内部资料,DRAFT" \
    --ocr auto --watermark-clean-scanned

  # 去文字水印但保留重复/半透明图片叠层
  pdf2word slides.pdf -o slides.docx -W --keep-watermark-images
  ```
- **桌面 GUI（`pdf2word gui`）**：在折叠选项面板的 **去水印 / Watermark Removal** 分组中默认已勾选 **启用去水印**，可直接填写逗号分隔关键词，并按需开关 **去除图片水印** 与 **扫描件去水印 (OCR)**；转换日志与状态栏会自动显示已去除的水印数量。
- **本地 Web 应用（`pdf2word web`）**：在高级设置中默认启用 **去除水印 / Remove Watermarks**，可配置关键词、图片水印开关与扫描件 OCR 去水印开关，转换完成后卡片上会展示 `去水印 N` 统计徽章。
- **Python API**：
  ```python
  from pdf2word import convert_pdf_to_docx

  res = convert_pdf_to_docx(
      "draft.pdf",
      "clean.docx",
      remove_watermarks=True,
      watermark_keywords=["机密", "内部资料", "DRAFT"],
      watermark_remove_images=True,
      watermark_clean_scanned=True,
  )
  print(f"成功: {res.success}, 已移除水印数: {res.watermarks_removed}")
  ```

---

## 四种使用方式

### 方式一：命令行界面（CLI）

安装后可直接运行 `pdf2word` 命令（或使用 `python -m pdf2word`）。

#### 1. 单文件转换

```bash
# 默认在同目录生成同名 report.docx
pdf2word report.pdf

# 指定输出路径并开启去水印
pdf2word report.pdf -o ./output/report.docx --remove-watermarks
```

#### 2. 批量目录转换（多线程）

```bash
# 批量转换整个文件夹（包含子目录），保留相对目录结构，使用 4 个并发线程
pdf2word ./pdfs/ -o ./docx_out/ --recursive --workers 4

# 同时指定多个输入文件或目录
pdf2word a.pdf b.pdf ./extra_pdfs/ -o ./docx_out/ -w 4
```

#### 3. 指定页码范围（1-based）

支持单页、闭区间以及开放区间（如 `-2` 表示前 2 页，`8-` 表示第 8 页至末尾）：

```bash
pdf2word book.pdf -o chapter1.docx --pages "1-3,5,8-"
pdf2word book.pdf -o preview.docx --pages "-2"
```

#### 4. 转换加密 PDF

```bash
pdf2word confidential.pdf -o decrypted.docx --password YOUR_SECRET
```

#### 5. 扫描件 OCR 转换与字体定制

```bash
# 自动检测扫描页（默认模式）
pdf2word scanned.pdf --ocr auto --ocr-lang chi_sim+eng --ocr-dpi 200

# 强制所有页面执行高分辨率 OCR，同时清理浅色水印并指定默认中英文字体
pdf2word scanned.pdf -o out.docx --ocr always --ocr-lang chi_sim+eng --ocr-dpi 300 \
  --remove-watermarks --watermark-clean-scanned \
  --cjk-font "SimSun" --latin-font "Times New Roman"

# 禁用 OCR（仅提取原生文本层）
pdf2word digital.pdf --ocr never
```

#### 6. 查看 PDF 元信息 & JSON 机器可读输出

```bash
# 查看页数、标题、作者等元数据
pdf2word info report.pdf
pdf2word info encrypted.pdf --password YOUR_SECRET --json

# 转换并输出 JSON 汇总（包含 watermarks_removed 字段，适合脚本与 CI/CD 集成）
pdf2word report.pdf -o report.docx -W --json
```

#### 常用 CLI 参数速查

| 参数 | 默认值 | 说明 |
| :--- | :--- | :--- |
| `-o, --output PATH` | 同目录同名 `.docx` | 输出 `.docx` 文件路径（单文件）或输出目录（批量） |
| `-r, --recursive` | `False` | 输入为目录时递归扫描子目录 |
| `-w, --workers N` | `4` | 批量转换的并发工作线程数 |
| `--pages SPEC` | 全部页面 | 1-based 页码范围，如 `"1-3,5,8-"` 或 `"-2"` |
| `--password SECRET` | `None` | 加密 PDF 的打开密码 |
| `--ocr {auto,always,never}` | `auto` | OCR 触发模式 |
| `--ocr-lang LANG` | `"chi_sim+eng"` | OCR 语言代码（支持 `+` 分隔多语言） |
| `--ocr-dpi N` | `200` | OCR 页面栅格化 DPI（允许范围 `50`–`1200`） |
| `-W, --remove-watermarks` | `False` | 启用文字、批注与图片智能去水印 |
| `--watermark-keywords STR` | `None` | 自定义水印关键词，逗号分隔（如 `"机密,内部资料,DRAFT"`） |
| `--keep-watermark-images` | `False` | 启用去水印时保留重复/半透明图片叠层 |
| `--watermark-clean-scanned` | `False` | OCR 前清理扫描页图像上的浅色水印 |
| `--no-tables` | `False` | 禁用结构化表格提取 |
| `--no-images` | `False` | 禁用嵌入图片提取 |
| `--no-headings` | `False` | 禁用自动标题检测 |
| `--no-lists` | `False` | 禁用自动列表检测 |
| `--no-headers-footers` | `False` | 禁用页眉/页脚识别与保留 |
| `--no-page-breaks` | `False` | 不在 PDF 页面之间插入 Word 分页符 |
| `--cjk-font NAME` | `"Microsoft YaHei"` | 默认中文字体（写入 OOXML `w:eastAsia`） |
| `--latin-font NAME` | `"Calibri"` | 默认英文字体（写入 OOXML `w:ascii` / `w:hAnsi`） |
| `-v, --verbose` | `False` | 输出详细调试日志 |
| `--json` | `False` | 以 JSON 格式向标准输出打印结果汇总 |
| `-V, --version` | — | 显示当前版本号并退出 |

> **退出码约定**：`0` 全部成功、`1` 转换失败、`2` 参数错误或输入文件不存在、`130` 用户中断（`Ctrl+C`）。

---

### 方式二：桌面图形界面（Desktop GUI）

基于 Python 标准库 `tkinter` / `ttk` 构建，**无需安装任何额外 GUI 框架**，在 Windows / macOS / Linux 下开箱即用：

```bash
pdf2word gui
# 或通过统一入口启动
pdf2word-gui
# 或模块方式
python -m pdf2word gui
```

**界面功能亮点**：
- **中英双语界面**（PDF 转 Word 转换器 / PDF to Word Converter），自动检测当前可用 OCR 引擎状态
- **一键启动网页版**：顶部工具栏提供 **启动网页版 / Web UI** 按钮，在后台守护线程启动本地 Web 服务（优先端口 `8765`，被占用时自动分配空闲端口）并自动打开浏览器，关闭桌面窗口时自动回收服务
- **灵活任务队列**：支持添加单个/多个 PDF 文件、添加整个文件夹（可选递归子目录）、移除选中项与清空列表
- **可视化统计表格**：实时展示每个文件的转换状态、页数、表格数、图片数、耗时与已去除水印提示
- **可折叠选项面板**：集中配置输出目录、页码范围、PDF 密码、OCR 模式与语言、**去水印选项组**（默认开启）、表格/图片/标题/分页符开关及并发线程数
- **全异步不卡顿**：后台线程执行转换，支持实时进度条、一键取消任务、实时日志面板与跨平台“打开输出目录”

---

### 方式三：本地 Web 应用（Local Web App）

基于 Python 标准库 `http.server.ThreadingHTTPServer` 驱动，**零外部 Web 框架依赖**，兼容 Python 3.10–3.13+（不依赖已移除的 `cgi` 模块）及 PyInstaller 打包运行：

```bash
# 默认监听 http://127.0.0.1:8765 并自动打开浏览器
pdf2word web

# 自定义监听地址与端口，且不自动弹窗（也支持别名 `pdf2word serve`）
pdf2word web --host 0.0.0.0 --port 9000 --no-browser
```

**Web 界面特性**：
- **现代响应式界面**：一键切换 **中文 / EN** 双语界面与 **浅色 / 深色（Dark/Light）** 主题
- **拖拽批量上传**：支持拖拽或选择多个 `.pdf` 文件，即时配置页码、密码、OCR、**去水印（默认开启）** 及版面选项
- **实时任务进度与取消**：动态展示逐页转换阶段、百分比进度条、页数/表格/图片/去水印/耗时统计以及警告提示，支持随时取消
- **便捷结果下载**：支持单文件直接下载 `.docx`（RFC 5987 完整兼容中文文件名），以及批量任务一键打包下载 `.zip`；临时文件按 1 小时 TTL 自动过期清理

---

### 方式四：Python API

#### 1. 快捷函数 `convert_pdf_to_docx`

适合单文件快速集成，关键字参数直接透传给 `ConversionOptions`：

```python
from pdf2word import convert_pdf_to_docx

result = convert_pdf_to_docx(
    "report.pdf",
    "report.docx",
    pages="1-5",
    ocr_mode="auto",           # 支持字符串 "auto"/"always"/"never" 或 OcrMode 枚举
    ocr_lang="chi_sim+eng",
    extract_tables=True,
    extract_images=True,
    remove_watermarks=True,
    watermark_keywords=["机密", "DRAFT"],  # 也支持逗号分隔字符串 "机密,DRAFT"
    watermark_remove_images=True,
    watermark_clean_scanned=False,
    default_cjk_font="Microsoft YaHei",
    default_latin_font="Calibri",
)

if result.success:
    print(
        f"转换成功: {result.output_path} "
        f"({result.pages_converted} 页, {result.tables_extracted} 表格, "
        f"{result.images_extracted} 图片, 去水印 {result.watermarks_removed}, "
        f"耗时 {result.elapsed_seconds:.2f}s)"
    )
else:
    print(f"转换失败: {result.error}")
```

#### 2. 完整控制 `PdfToWordConverter`（进度回调、取消、批量与元数据检查）

```python
import threading
from pathlib import Path
from pdf2word import (
    ConversionOptions,
    ConversionProgress,
    ConversionResult,
    OcrMode,
    PdfToWordConverter,
)

options = ConversionOptions(
    pages="1-10",
    password=None,
    ocr_mode=OcrMode.AUTO,
    ocr_lang="chi_sim+eng",
    ocr_dpi=200,
    extract_tables=True,
    extract_images=True,
    detect_headings=True,
    detect_lists=True,
    preserve_headers_footers=True,
    keep_page_breaks=True,
    default_cjk_font="Microsoft YaHei",
    default_latin_font="Calibri",
    remove_watermarks=True,
    watermark_keywords=["内部资料", "DRAFT"],
    watermark_remove_images=True,
    watermark_clean_scanned=False,
)

converter = PdfToWordConverter(options)

# 1) 查看 PDF 元数据
meta = converter.inspect("report.pdf")
print(f"标题: {meta.title}, 页数: {meta.page_count}")

# 2) 单文件转换（带进度回调与协作式取消）
cancel_event = threading.Event()

def on_progress(p: ConversionProgress) -> None:
    print(f"[{p.stage}] {p.current_page}/{p.total_pages} ({p.percent:.1f}%) {p.message}")

res = converter.convert(
    "report.pdf",
    output_path="out/report.docx",
    progress_callback=on_progress,
    cancel_event=cancel_event,
    raise_on_error=False,  # 设为 True 时直接抛出 Pdf2WordError 子类异常
)

# 3) 多线程批量转换
pdf_list = list(Path("./pdfs").glob("*.pdf"))

def on_batch_item(done: int, total: int, item_res: ConversionResult) -> None:
    status = "OK" if item_res.success else f"FAIL: {item_res.error}"
    print(f"({done}/{total}) {Path(item_res.input_path).name} -> {status}")

results = converter.convert_batch(
    pdf_list,
    output_dir="./docx_out",
    max_workers=4,
    base_input_dir="./pdfs",
    progress_callback=on_batch_item,
    cancel_event=cancel_event,
)
```

---

## VS Code 运行与一键打包 `.exe`

项目已内置完整的 VS Code 任务与调试配置（`.vscode/tasks.json`、`.vscode/launch.json`）以及 PyInstaller 打包脚本（`packaging/`），无需手工编写打包命令。

### 1. 在 VS Code 中打开项目

1. 在 VS Code 中选择 **File → Open Folder...**，打开项目目录：
   ```text
   C:\Users\longb\.gemini\antigravity\scratch\pdf2word
   ```
2. 选择 Python 3.10+ 解释器（`Ctrl+Shift+P` → `Python: Select Interpreter`）。
3. 首次运行建议先执行任务安装依赖与打包工具：按 `Ctrl+Shift+P` → `Tasks: Run Task` → 选择 **`Install Dependencies (安装依赖)`**（等价于 `python -m pip install -e ".[dev,packaging]"`）。

#### 内置 VS Code 任务与调试配置

- **Tasks（`.vscode/tasks.json`）**：
  - `Install Dependencies (安装依赖)`：安装核心依赖、`pytest` 与 `pyinstaller`
  - `Run Tests (运行测试 pytest)`：默认测试任务，运行 `python -m pytest -v`
  - `Launch Desktop GUI (启动桌面版)`：启动桌面 GUI（`python -m pdf2word.app_entry`）
  - `Launch Web UI (启动网页版)`：启动本地 Web 服务（`http://127.0.0.1:8765`）
  - `Build Windows EXE (打包 PDF2Word.exe)`：**默认构建任务（快捷键 `Ctrl+Shift+B`）**
- **Debug Launch（`.vscode/launch.json`，按 `F5` 选择启动）**：
  - `PDF2Word: Desktop GUI (桌面版)`
  - `PDF2Word: Web UI (网页版)`
  - `PDF2Word: CLI Convert (命令行转换)`（弹窗输入 PDF 路径并启用 `--remove-watermarks -v`）
  - `PDF2Word: Pytest (调试测试)`

### 2. 一键打包生成 `dist\PDF2Word.exe`

支持以下三种方式（最终产物均为独立的 **`dist\PDF2Word.exe`**）：

1. **VS Code 快捷键打包（最便捷）**：
   - 在 VS Code 中直接按 **`Ctrl+Shift+B`**，自动执行 `python packaging/build_exe.py`（先运行 `pytest`，通过后由 PyInstaller 根据 `packaging/pdf2word.spec` 打包单文件 `.exe`）。
2. **Windows 一键批处理脚本**：
   - 双击或在终端运行：
     ```bat
     packaging\build_exe.bat
     ```
   - 脚本会自动检测 `python` / `py -3`，安装 `.[dev,packaging]`，运行 `pytest`，并调用 `packaging\build_exe.py --skip-tests` 生成 `dist\PDF2Word.exe`。
3. **命令行脚本（支持高级构建选项，缺失依赖时默认自动安装）**：
   ```powershell
   # 直接运行：自动检测并安装缺失依赖、运行测试并构建单文件 dist\PDF2Word.exe
   python packaging\build_exe.py

   # 强制重新检查/升级依赖后构建
   python packaging\build_exe.py --install-deps

   # 禁止自动安装依赖，或跳过测试快速构建
   python packaging\build_exe.py --no-install-deps --skip-tests

   # 启用控制台窗口（适合需要查看 CLI 标准输出或排错时使用）
   python packaging\build_exe.py --console

   # 打包为文件夹分发版（dist\PDF2Word\PDF2Word.exe，启动速度更快）
   python packaging\build_exe.py --onedir
   ```

> **打包细节说明**：`packaging/pdf2word.spec` 已自动内置 `src/pdf2word/web/static` 静态资源、`python-docx` 默认模板（`collect_data_files("docx")`）以及 PyMuPDF（`fitz`/`pymupdf`）动态库与隐藏导入，确保单文件 `.exe` 拷贝到未安装 Python 的 Windows 电脑后依然能正常转换与启动内置 Web UI。

### 3. 运行 `PDF2Word.exe`

- **双击启动（零参数）**：直接弹出 **Desktop GUI 桌面图形界面**（窗口模式无黑框闪烁，支持高 DPI 缩放）；点击顶部 **启动网页版 / Web UI** 按钮即可在浏览器中无缝使用网页版。
- **命令行模式（带参数）**：在终端或脚本中携带参数调用即自动进入完整 CLI 模式：
  ```powershell
  .\dist\PDF2Word.exe report.pdf -o report.docx --remove-watermarks
  .\dist\PDF2Word.exe .\pdfs\ -o .\docx_out\ --recursive --workers 4
  .\dist\PDF2Word.exe web --port 8765
  .\dist\PDF2Word.exe info report.pdf
  ```
  > 提示：默认打包采用无控制台窗口模式（`console=False`）以优化双击体验；如果主要作为命令行工具并希望在终端实时看到输出，请使用 `python packaging\build_exe.py --console` 重新打包。

---

## 运行测试

安装开发依赖后使用 `pytest` 运行完整测试套件：

```bash
pip install -e ".[dev]"
pytest -v
```

按模块单独运行：

```bash
# 纯 Python 单元测试（无需任何外部依赖即可运行）
pytest tests/test_models_utils.py tests/test_watermark.py -v

# 提取器、DOCX 流水线、CLI 与本地 Web API 集成测试
pytest tests/test_extractors.py tests/test_docx_pipeline.py tests/test_cli_web.py -v
```

> **说明**：测试夹具在 `tests/conftest.py` 中通过 PyMuPDF 动态生成测试用 PDF（包含富文本、表格、图片、加密 PDF 与扫描页）；若当前环境未安装 `PyMuPDF`，相关端到端用例会自动跳过（`pytest.importorskip("fitz")`），纯单元测试仍可完整通过。

---

## 常见问题与故障排除（FAQ）

### 1. 扫描版 PDF 转换后没有文字或提示 OCR 不可用？
- **原因**：扫描版 PDF 本质上是整页图片，不含嵌入文字层，需要借助 OCR 引擎识别文字。
- **解决**：
  1. 推荐安装开箱即用的中英文 OCR 引擎：`pip install rapidocr-onnxruntime`（或 `pip install -e ".[ocr]"`）。
  2. 若选用 `pytesseract`，除 Python 包外还需在操作系统中安装 **Tesseract OCR** 可执行程序，并确保语言包（如 `chi_sim.traineddata`）位于 `tessdata` 目录且 `tesseract` 已加入系统 `PATH`。
  3. 在 `--ocr auto` 模式下，若未检测到可用 OCR 引擎，工具会在结果 `warnings` 中给出提示并自动回退到标准提取（保留页面原图）；若希望缺失 OCR 时严格报错，请使用 `--ocr always`。
  4. 若扫描件带有浅灰/淡色水印干扰识别，建议同时启用 `--remove-watermarks --watermark-clean-scanned`，并将 `--ocr-dpi` 提高至 `250`–`300`。

### 2. 去水印没有去掉某些特殊水印，或者担心误删正文？
- 对于深色、水平排版且仅单页出现的定制水印（如公司名称或用户账号），请通过 `--watermark-keywords "关键词1,关键词2"` 或 GUI/Web 的自定义关键词输入框精确指定。
- 若多页 PDF 中的正常插图恰好每页重复出现（如产品图标），可附加 `--keep-watermark-images`（或在 GUI/Web 取消勾选“去除图片水印”）仅去除文字/批注水印。
- 页眉和页脚（位于页面顶部和底部 10% 区域内）已与跨页重复水印检测隔离，不会被误判为正文水印。

### 3. 中文在 Word 或 WPS 中显示字体不对或出现方框？
- `pdf2word` 会将 PDF 内嵌字体的子集前缀（如 `ABCDEE+SimSun`）自动清洗，映射为 Word/WPS 标准字体（如 `宋体`、`黑体`、`微软雅黑`、`楷体`、`仿宋`），并在底层 OOXML 中同时写入 `w:eastAsia`（东亚字体）与 `w:ascii`/`w:hAnsi`（西文字体）。
- 如果目标系统（如 Linux LibreOffice 或精简容器环境）缺少 `Microsoft YaHei`，可通过 `--cjk-font "SimSun"` 或 `--cjk-font "Noto Sans CJK SC"` 指定本机已安装的中文字体。

### 4. 打开加密 PDF 报错 `EncryptedPdfError`？
- 使用 CLI 的 `--password <密码>` 参数、GUI/Web 设置面板中的密码输入框，或在 `ConversionOptions(password=...)` 中传入打开密码。
- 若密码正确但仍提示无法打开，请确认该 PDF 未采用非标准 DRM 加密插件。

### 5. 无框线表格或复杂合并单元格识别不理想？
- 建议安装可选依赖 `pdfplumber`（`pip install -e ".[pdfplumber]"`）以启用二级表格提取回退。
- 如文档中包含大量多栏排版且不想将其误判为表格，可通过 `--no-tables` 或 `ConversionOptions(extract_tables=False)` 关闭表格提取，仅保留段落版面。

### 6. 大批量转换如何调优速度与内存？
- 通过 `--workers N`（CLI）或 `convert_batch(..., max_workers=N)` 控制并发度；纯文本 PDF 建议设为 CPU 核心数（默认 `4`），高 DPI 扫描件 OCR 建议降低至 `1`–`2` 以避免内存峰值过高。

---

## 架构、更新日志与开源协议

- **架构与二次开发**：想深入了解流水线架构、去水印模块设计、`DocumentIR` 中间表示以及如何扩展自定义 OCR 后端或提取器，请参阅 [ARCHITECTURE.md](ARCHITECTURE.md)。
- **版本更新日志**：查看完整版本历史与变更详情，请参阅 [CHANGELOG.md](CHANGELOG.md)。
- **开源协议**：本项目基于 [MIT License](LICENSE) 开源。
