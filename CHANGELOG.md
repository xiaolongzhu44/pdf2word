# 更新日志（Changelog）

本项目遵循 [Keep a Changelog](https://keepachangelog.com/zh-CN/1.1.0/) 规范，并采用 [语义化版本（Semantic Versioning）](https://semver.org/lang/zh-CN/) 进行版本管理。

---

## [1.0.0] - 2026-11-28

首个正式发布版本，提供完整的 PDF 转 Word (`.docx`) 转换引擎、智能去水印、四大交互端（CLI / 桌面 GUI / 本地 Web UI / Python API）以及 Windows 独立 `.exe` 一键打包方案。

### Added（新增功能）

- **核心 PDF 解析与版面分析引擎 (`src/pdf2word/extract/`)**
  - `PdfDocumentReader`：以 PyMuPDF (`fitz`) 为主引擎，支持 `pdfplumber` / `pypdf` 自动回退；支持密码解密、URI 超链接提取、文字旋转角与不透明度提取、跨页页眉/页脚识别及页边距估算。
  - `LayoutAnalyzer`：支持多栏（2 栏及以上）阅读顺序重构、通栏横幅保持、智能段落合并、英文断词去连字符、中英文混排智能拼接、对齐方式检测，以及多级标题（`Heading 1`–`Heading 4`）和无序/有序列表识别。
  - `TableExtractor`：三级表格提取策略（PyMuPDF `find_tables()` + 矢量绘图底纹/边框检测 → `pdfplumber` → 保守无框线对齐网格启发式），支持合并单元格（`rowspan` / `colspan`）与重叠去重。
  - `MediaExtractor` 与 `OcrEngine`：支持嵌入位图提取、`smask` Alpha 透明通道合成、CMYK/非常规色彩转 RGB PNG/JPEG；惰性探测 `rapidocr-onnxruntime` → `pytesseract` → `easyocr` 三种 OCR 后端，支持 `auto` / `always` / `never` 模式与中英混合识别（默认 `chi_sim+eng`）。
- **智能去水印引擎 (`src/pdf2word/extract/watermark_remover.py`)**
  - `WatermarkRemover` 与 `WatermarkProfile`：支持旋转/斜向文字水印（10°–170°）、浅灰/半透明水印、自定义中英文关键词、跨页重复正文文字与图片水印（`xref` / MD5 `content_hash` 及半透明/浅色叠层检测）、PDF `Watermark` / `Stamp` 批注过滤，以及扫描件 OCR 前图像去水印预处理（`clean_page_image_for_ocr`）。
- **高保真 Word (`.docx`) 渲染器 (`src/pdf2word/writer/`)**
  - `DocxBuilder` 与 `styles.py`：类型化中间表示（`DocumentIR`）到 OOXML 渲染，显式配置中英双字体 `w:eastAsia` / `w:ascii` / `w:hAnsi`、常用中英字体家族自动映射、真实可点击超链接、固定列宽与安全合并单元格、页面方向/尺寸自适应分节、分页符与页眉/页脚保留。
- **转换编排与 Python API (`src/pdf2word/converter.py`)**
  - 提供 `PdfToWordConverter`（`convert`、`convert_batch`、`inspect`）与快捷函数 `convert_pdf_to_docx`，支持多线程批量并发（`ThreadPoolExecutor`）、实时进度回调（`ConversionProgress`）与协作式取消（`threading.Event`）。
- **多端用户界面**
  - **命令行（CLI）**：支持 `pdf2word` / `python -m pdf2word` 单文件、批量目录（`--recursive` / `--workers`）、页码范围（`--pages`）、加密 PDF、OCR、去水印（`-W` / `--remove-watermarks` / `--watermark-keywords` / `--keep-watermark-images` / `--watermark-clean-scanned`）、`--json` 输出、`--version` 以及 `info` / `gui` / `web`（`serve`）子命令。
  - **桌面图形界面（Desktop GUI）**：零外部依赖 Tkinter/ttk 双语界面（`pdf2word gui` / `pdf2word-gui`），支持文件/目录队列、可折叠转换与去水印选项、多线程异步不卡顿、取消任务、实时日志及顶部“一键启动网页版”按钮。
  - **本地 Web 应用（Local Web UI）**：零外部 Web 框架依赖的 `ThreadingHTTPServer`（兼容 Python 3.10–3.13+，不依赖已移除的 `cgi` 模块），支持中英切换、亮色/暗色主题、拖拽批量上传、去水印配置、实时进度、单文件 `.docx`（RFC 5987 UTF-8 中文文件名）与批量 `.zip` 下载、临时任务 TTL 自动清理。
- **Windows `.exe` 打包与 VS Code 集成 (`packaging/`, `.vscode/`, `src/pdf2word/app_entry.py`)**
  - 统一入口 `app_entry.py`（双击无参启动桌面 GUI，带参转发完整 CLI，兼容 PyInstaller `sys._MEIPASS` 静态资源与高 DPI）。
  - 提供 `packaging/pdf2word.spec`（PyInstaller 6.x，自动打包 Web 静态资源、`python-docx` 模板与 PyMuPDF 动态库）、`packaging/build_exe.py`（默认自动安装缺失依赖，支持 `--no-install-deps` / `--skip-tests` / `--console` / `--onedir`）、`packaging/build_exe.bat` 及 `.vscode/tasks.json`（`Ctrl+Shift+B` 默认打包任务）与 `.vscode/launch.json`。
- **测试、文档与许可协议**
  - 完整 `pytest` 单元与集成测试套件（`tests/test_models_utils.py`、`test_extractors.py`、`test_watermark.py`、`test_docx_pipeline.py`、`test_cli_web.py`），完整中文 `README.md`、`ARCHITECTURE.md` 及 MIT `LICENSE`。

### Fixed & Hardened（稳定性修复与防御性加固）

- **学术论文 PDF 元数据超长崩溃修复**：新增 `sanitize_core_property()`，清洗非法 XML 控制字符与 `\xa0`/换行，并将 `title` / `author` / `subject` 严格截断至 `<= 255` 字符，彻底解决学术 PDF 将整段 Abstract 写入 `subject` 导致 `python-docx` 抛出 255 字符上限 `ValueError` 的问题。
- **极端排版与脏数据防护**：加固 `DocxBuilder` / `styles.py` 的超链接协议白名单与回退渲染、Microsoft Word 22 英寸页面尺寸上限与 63 列表格上限保护、全数值字段有限值钳制；加固 `pdf_reader.py` 与 `layout_analyzer.py` 对 `NaN`/`Inf` 坐标、反向矩形及超大坐标柱状图分配的防御检查；优化桌面 GUI 多行错误日志的格式化显示。

[1.0.0]: ../../releases/tag/v1.0.0
