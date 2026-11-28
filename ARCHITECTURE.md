# pdf2word 架构设计文档（Architecture）

本文档介绍 **pdf2word** 的整体转换流水线、模块职责划分、去水印引擎与 Windows `.exe` 打包架构、中间表示（`DocumentIR`）的设计哲学，以及二次开发与扩展指南。

---

## 1. 整体转换流水线（Pipeline Overview）

`pdf2word` 采用经典的 **前端多接口（含独立 `.exe` 统一入口）→ 编排层 → 提取/去水印/分析层 → 类型化中间表示（IR）→ 渲染输出层** 分层架构。所有 PDF 解析、去水印与 OCR 细节均在进入 `DocxBuilder` 之前归一化为与后端无关的 `DocumentIR`：

```mermaid
flowchart TD
    subgraph Interfaces["用户接口与分发入口层 (Interfaces & Packaging)"]
        ENTRY["app_entry.py\n(PDF2Word.exe / pdf2word-gui 统一入口\n无参启动 GUI · 带参转发 CLI)"]
        CLI["CLI (cli.py / __main__.py)"]
        GUI["Desktop GUI (gui.py - Tkinter\n内置一键启动 Web UI 按钮)"]
        WEB["Local Web App (web/server.py + static/\n支持 PyInstaller _MEIPASS 静态路径)"]
        API["Python API (convert_pdf_to_docx / PdfToWordConverter)"]
    end

    subgraph Orchestrator["编排与并发层 (converter.py)"]
        CONV["PdfToWordConverter\n单文件 / ThreadPoolExecutor 批量\n进度回调 · 协作式取消"]
    end

    subgraph Extract["提取、去水印与版面分析层 (extract/)"]
        READER["PdfDocumentReader\nPyMuPDF主引擎 / pdfplumber·pypdf回退\n解密 · 文本Span(含rotation/opacity) · 超链接"]
        RAW["RawPageData[]\n(原始文本块 + fitz_page / pdfplumber_page)"]
        WM_TEXT["WatermarkRemover\nanalyze_document() + filter_raw_page()\n斜向/浅灰/半透明/关键词/跨页重复/批注过滤"]
        OCR_CHK{"OcrEngine.needs_ocr()?"}
        OCR["OcrEngine.ocr_page()\n可选 clean_page_image_for_ocr()\nRapidOCR -> PyTesseract -> EasyOCR"]
        TBL["TableExtractor\nPyMuPDF -> pdfplumber -> 无框线启发式"]
        MEDIA["MediaExtractor\n位图提取(含xref/MD5) · smask透明合成 · CMYK转RGB"]
        WM_IMG["WatermarkRemover.filter_images()\n跨页重复xref/hash · 半透明/浅色叠层过滤"]
        LAYOUT["LayoutAnalyzer\n排除表格区域 · 多栏排序 · 段落合并\n标题/列表识别 · 中英智能拼接"]
        MERGE["_merge_blocks_reading_order()\n段落 + 表格 + 图片 多栏感知融合"]
    end

    subgraph IR["类型化中间表示 (models.py)"]
        DOCIR["DocumentIR\nDocumentMetadata + list[PageContent]\nPageBlock = ParagraphBlock | TableBlock | ImageBlock"]
    end

    subgraph Writer["Word 渲染输出层 (writer/)"]
        STYLES["styles.py\n中英字体映射 · OOXML w:rFonts\nXML控制字符清洗 · 单元格/超链接XML"]
        BUILDER["DocxBuilder.build()\n页面分节/分页 · 页眉页脚\n标题/列表/合并表格/等比图片"]
        DOCX[("Editable .docx")]
    end

    ENTRY -- "带参数" --> CLI
    ENTRY -- "无参数/双击" --> GUI
    GUI -. "一键启动网页版" .-> WEB

    CLI --> CONV
    GUI --> CONV
    WEB --> CONV
    API --> CONV

    CONV --> READER
    READER --> RAW
    RAW --> WM_TEXT
    WM_TEXT --> OCR_CHK

    OCR_CHK -- "是 (扫描页 / ALWAYS)" --> OCR
    OCR -- "OcrUnavailableError 且 AUTO\n降级警告并回退" --> TBL
    OCR -- "ParagraphBlock[]" --> MERGE

    OCR_CHK -- "否 (原生文本页 / NEVER)" --> TBL
    WM_TEXT --> MEDIA
    MEDIA --> WM_IMG
    TBL -- "exclude_bboxes" --> LAYOUT
    WM_TEXT --> LAYOUT

    TBL --> MERGE
    WM_IMG --> MERGE
    LAYOUT --> MERGE

    MERGE --> DOCIR
    DOCIR --> BUILDER
    STYLES -.-> BUILDER
    BUILDER --> DOCX
```

### 单文件转换生命周期

1. **初始化与参数校验**：`PdfToWordConverter.convert()` 校验 `cancel_event`，调用 `resolve_output_path()` 解析输出路径，以 `with PdfDocumentReader(...)` 上下文管理器打开 PDF 并解密。
2. **页码解析与原始提取（`stage="read"`）**：通过 `parse_page_range()` 将 1-based 页码字符串（如 `"1-3,5,8-"`、`"-2"`）转为排序去重的 0-based 索引列表，逐页调用 `reader.extract_page_raw(idx)` 构建 `RawPageData`（包含每个 `RawSpan` 的旋转角 `rotation` 与透明度 `opacity`）。
3. **前置去水印分析与文本清洗（当 `options.remove_watermarks=True`）**：
   - 在页眉/页脚检测与正文字号估计**之前**，调用 `watermark_remover.analyze_document(raw_pages)` 生成 `WatermarkProfile`（跨页重复正文文本、重复图片 `xref` 与 MD5 `content_hash`）。
   - 逐页运行 `watermark_remover.filter_raw_page(raw_page, wm_profile)` 移除文字水印与水印/印章批注区域的文本，防止大字号或重复水印污染后续的页眉/页脚检测、正文字号众数统计与扫描页判定。
4. **文档级全局统计**：
   - 若开启 `preserve_headers_footers`，调用 `reader.detect_headers_footers(raw_pages)` 跨页统计顶部/底部 8% 区域的高频重复行（忽略页码数字）。
   - 调用 `layout_analyzer.estimate_body_font_size(raw_pages)` 按字符加权计算全文档正文字号众数，作为标题层级判定的基准。
5. **逐页提取、图片去水印与结构化（`stage="extract"` / `"ocr"`）**：
   - 先调用 `ocr_engine.needs_ocr(raw_page)`：若需 OCR，执行 `ocr_engine.ocr_page(raw_page)`（若同时启用了 `remove_watermarks` 与 `watermark_clean_scanned`，会在推理前调用 `WatermarkRemover.clean_page_image_for_ocr()` 清洗扫描页浅色水印）；当 `OcrUnavailableError` 发生时，`OcrMode.ALWAYS` 向上报错，`OcrMode.AUTO` 记录警告并优雅回退到标准提取路径。
   - 标准提取路径依次执行 `TableExtractor.extract_tables()`、`MediaExtractor.extract_images()`（记录每张图的 `xref` 与 `content_hash`），随后通过 `watermark_remover.filter_images(page_images, raw_page, wm_profile)` 过滤重复/半透明/浅色图片水印并累加 `watermarks_removed`。
   - 将已提取表格的 `BBox` 列表作为 `exclude_bboxes` 传入 `LayoutAnalyzer.analyze_page()`，避免表格内文字重复生成正文段落。
   - 通过 `_merge_blocks_reading_order()` 将 `ParagraphBlock`、`TableBlock`、`ImageBlock` 按自然阅读顺序（支持通栏横幅分段 + 多栏列内从上到下）融合为 `PageContent.blocks`。
6. **OOXML 生成与落盘（`stage="write"` → `"done"`）**：将组装好的 `DocumentIR` 交给 `DocxBuilder(options).build(doc_ir, out_path)` 写入 `.docx`，返回包含 `pages_converted`、`tables_extracted`、`images_extracted`、`ocr_pages`、`watermarks_removed`、`elapsed_seconds` 与 `warnings` 的 `ConversionResult`。

---

## 2. 目录结构与模块职责

```text
pdf2word/
├── pyproject.toml                   # 包元数据、依赖、extras（含 packaging）与 pdf2word/pdf2word-gui 入口
├── requirements.txt                 # 核心依赖清单
├── README.md                        # 用户文档、去水印与 VS Code 打包指南
├── ARCHITECTURE.md                  # 架构设计与扩展指南（本文档）
├── .vscode/
│   ├── tasks.json                   # VS Code 一键安装、测试、启动 GUI/Web 与 Ctrl+Shift+B 打包 EXE 任务
│   └── launch.json                  # VS Code debugpy 调试配置（Desktop GUI / Web UI / CLI / Pytest）
├── packaging/
│   ├── pdf2word.spec                # PyInstaller 6.x 单文件/文件夹打包规格（内嵌 Web 静态资源与 docx 模板）
│   ├── build_exe.py                 # 跨参数 Python 打包脚本（--install-deps/--skip-tests/--console/--onedir）
│   └── build_exe.bat                # Windows UTF-8 一键打包批处理脚本
├── src/pdf2word/
│   ├── __init__.py                  # 顶层公共 API 导出（PEP 562 延迟导入 converter）
│   ├── __main__.py                  # `python -m pdf2word` 模块入口
│   ├── app_entry.py                 # `PDF2Word.exe` 与 `pdf2word-gui` 统一入口（freeze_support/资源路径/GUI与CLI分发）
│   ├── models.py                    # IR 数据模型、几何/颜色原语、选项（含去水印）与结果类型
│   ├── exceptions.py                # 7 类结构化异常层次
│   ├── utils.py                     # 页码解析、单位换算、CJK 判定、文件发现与路径解析
│   ├── converter.py                 # 单文件与多线程批量转换编排器（集成 WatermarkRemover）
│   ├── cli.py                       # argparse 命令行与 rich/ASCII 进度渲染
│   ├── gui.py                       # 零依赖 Tkinter/ttk 桌面 GUI（含去水印面板与一键启动 Web UI）
│   ├── extract/
│   │   ├── __init__.py              # 提取器子包导出（含 WatermarkRemover / WatermarkProfile）
│   │   ├── pdf_reader.py            # 多后端 PDF 读取、字体/旋转/透明度/超链接提取与页眉页脚检测
│   │   ├── watermark_remover.py     # 文字/批注/图片/扫描件去水印引擎与文档级 WatermarkProfile
│   │   ├── layout_analyzer.py       # 多栏排序、段落合并、标题/列表识别与中英拼接
│   │   ├── table_extractor.py       # 三级表格检测、合并单元格与边框/底纹提取
│   │   ├── media_extractor.py       # 嵌入图片提取（含 xref/MD5）、smask 合成、色彩归一化与整页渲染
│   │   └── ocr_engine.py            # 可插拔多后端 OCR 引擎（支持扫描件去水印预处理）
│   ├── writer/
│   │   ├── __init__.py              # 写入器子包导出
│   │   ├── styles.py                # 字体映射、XML 清洗与 ECMA-376 OOXML 底层辅助
│   │   └── docx_builder.py          # DocumentIR -> .docx 文档构建器
│   └── web/
│       ├── __init__.py              # 导出 create_server / run_server
│       ├── server.py                # 零依赖 ThreadingHTTPServer（支持 PyInstaller _MEIPASS 静态目录）与 REST API
│       └── static/
│           ├── index.html           # 响应式双语 Web UI 页面（含去水印控制）
│           ├── style.css            # 亮色/暗色主题样式
│           └── app.js               # 拖拽上传、去水印参数提交、轮询进度、取消与下载交互逻辑
└── tests/
    ├── conftest.py                  # 动态 PDF 生成夹具与纯 Python RawPageData 夹具
    ├── test_models_utils.py         # 数据模型与工具函数零依赖单元测试
    ├── test_watermark.py            # WatermarkRemover 单元测试、端到端去水印、CLI 与 app_entry 测试
    ├── test_extractors.py           # 文本/版面/表格/OCR 提取器测试
    ├── test_docx_pipeline.py        # DocxBuilder 与端到端转换流水线测试
    └── test_cli_web.py              # CLI 参数与本地 Web Server REST API 集成测试
```

### 核心模块职责一览

| 模块 | 核心类 / 函数 | 关键职责与技术要点 |
| :--- | :--- | :--- |
| `models.py` | `DocumentIR`, `PageContent`, `ParagraphBlock`, `TableBlock`, `ImageBlock`, `RawPageData`, `ConversionOptions`, `ConversionProgress`, `ConversionResult` | 定义全链路数据契约；内置 `BBox` 几何运算与 `Color` 转换；`RawSpan` 携带 `rotation`/`opacity`，`ImageBlock` 携带 `xref`/`content_hash`，`ConversionOptions` / `ConversionResult` 内置去水印配置与计数 |
| `exceptions.py` | `Pdf2WordError` 及 6 个子类 | `InvalidPdfError`、`EncryptedPdfError`、`PageRangeError`、`OcrUnavailableError`、`RenderError`、`ConversionCancelledError` |
| `utils.py` | `parse_page_range`, `pt_to_emu`, `pt_to_inches`, `is_cjk_char`, `contains_cjk`, `discover_pdfs`, `resolve_output_path` | 1-based 页码解析（支持 `1-3,5,8-`、`-2`）、排版点转 EMU/英寸、全 Unicode 区块 CJK 检测、批量目录镜像路径解析 |
| `extract/pdf_reader.py` | `PdfDocumentReader` | PyMuPDF（`fitz`）主引擎 + `pdfplumber`/`pypdf` 回退；剥离 `ABCDEE+` 字体子集前缀、解析粗体/斜体/上下标/颜色/URI 链接、由方向向量 `(dx, dy)` 计算旋转角并提取 `opacity`，以及跨页页眉页脚检测与页边距估算 |
| `extract/watermark_remover.py` | `WatermarkRemover`, `WatermarkProfile` | 5 维文字水印判定（用户关键词、10°–170° 旋转角、`opacity < 0.65`、浅灰大字/居中/内置词、跨页正文 5% 坐标聚类重复）+ PyMuPDF 水印/印章批注过滤 + 跨页重复/半透明/浅色图片水印过滤 + Pillow 扫描件 OCR 去水印预处理 |
| `extract/layout_analyzer.py` | `LayoutAnalyzer` | 过滤与表格重叠度 `>= 0.5` 的文本行、剥离页眉页脚区、水平投影分栏排序、基于行距/缩进/字号/对齐的段落合并、英文断行去连字符、中文字间去多余空格、标题（H1–H4）与列表识别 |
| `extract/table_extractor.py` | `TableExtractor` | 三级降级策略：① PyMuPDF `find_tables()` + `get_drawings()` 填充色与边框检测；② `pdfplumber_page.find_tables()`；③ 保守的无框线对齐列网格启发式检测；支持 `rowspan`/`colspan` 与重叠去重 |
| `extract/media_extractor.py` | `MediaExtractor`, `render_page_as_image` | `get_images(full=True)` + `get_image_rects(xref)` 提取；填充 `xref` 与 MD5 `content_hash` 供去水印模块使用；`smask` 软蒙版合成 RGBA；CMYK/非常规色彩转 RGB PNG/JPEG；过滤 `<8pt`/`<8px` 装饰图与透明/纯白全页背景图 |
| `extract/ocr_engine.py` | `OcrEngine` | 惰性探测 `rapidocr` → `pytesseract` → `easyocr`；`AUTO` 模式下当非空白字符 `<15` 且图片覆盖面积（精确扫描线并集面积）`>35%` 或传入无文本 `page_image_bytes` 时自动触发；支持在 OCR 前按选项调用 `WatermarkRemover.clean_page_image_for_ocr()` |
| `writer/styles.py` | `configure_document_styles`, `resolve_fonts`, `sanitize_xml_text`, `set_run_fonts`, `add_hyperlink` 等 | 内置 50+ CJK 与 40+ Latin PDF PostScript 字体到 Word/WPS 字体家族映射；清洗非法 XML 1.0 控制字符与代理项；严格遵循 ECMA-376 子节点顺序操作 OOXML |
| `writer/docx_builder.py` | `DocxBuilder` | 写入文档元数据；检测页面尺寸/横向纵向变化以按需创建新节（`WD_SECTION.NEW_PAGE`），否则按 `keep_page_breaks` 插入分页符；安全边界检查防止表格非法重叠合并；损坏图片容错跳过不中断整文档输出 |
| `converter.py` | `PdfToWordConverter`, `convert_pdf_to_docx` | 编排单文件转换、`inspect()` 元数据检查与 `ThreadPoolExecutor` 并发批量转换；在前置阶段集成 `WatermarkRemover`，并把 `watermarks_removed` 写入 `ConversionResult` |
| `app_entry.py` | `main()`, `get_resource_path()` | PyInstaller `.exe` 与 `pdf2word-gui` 统一入口：首行调用 `multiprocessing.freeze_support()`、修复 `--noconsole` 下 `sys.stdout/stderr is None`、开启 Windows 高 DPI 感知、带参转发 `cli.main()`、无参启动 `gui.launch_gui()` 并以 Tk/Win32 对话框捕获启动异常；提供兼容 `sys._MEIPASS` 的资源路径解析 |
| `cli.py` & `gui.py` | `main()`, `launch_gui()`, `Pdf2WordApp` | CLI 支持直接转换（含去水印参数）与 `gui`/`web`/`serve`/`info` 子命令；GUI 严格遵守线程安全规范（工作线程经 `queue.Queue` + `root.after` 更新 UI），提供去水印选项组与一键启动内嵌 Web UI 按钮 |
| `web/server.py` | `create_server()`, `run_server()`, `Pdf2WordWebServer` | 纯标准库 `ThreadingHTTPServer`，兼容 `sys._MEIPASS` 静态目录与 Python 3.13+（基于 `email.parser` 无 `cgi` 依赖）；解析去水印表单字段并返回 `watermarks_removed`；具备路径穿越防护、RFC 5987 UTF-8 文件名与 TTL 清理 |
| `packaging/` & `.vscode/` | `pdf2word.spec`, `build_exe.py`, `build_exe.bat`, `tasks.json`, `launch.json` | PyInstaller 6.x 单文件/文件夹打包规格（内嵌 `web/static`、`docx` 模板与 `fitz` 二进制）、自动化构建与测试脚本、VS Code `Ctrl+Shift+B` 一键打包与 `debugpy` 调试集成 |

### 本地 Web REST API 端点一览

| 方法与路径 | 功能说明 |
| :--- | :--- |
| `GET /` / `GET /static/<file>` | 提供静态 Web UI 资源（兼容 PyInstaller `_MEIPASS`，带严格的路径规范化与目录穿越拦截） |
| `GET /api/health` | 返回 `{status, version, ocr_backend}` 供前端展示服务与 OCR 状态 |
| `POST /api/jobs` | 接收 `multipart/form-data`（支持多文件 `files` + 转换/去水印参数 `remove_watermarks`、`watermark_keywords`、`watermark_remove_images`、`watermark_clean_scanned` 等），单文件上限 100 MB / 批量上限 512 MB |
| `GET /api/jobs/<job_id>` | 查询任务状态、每个文件的实时页码进度/阶段/统计（含 `watermarks_removed`）/警告与下载链接 |
| `POST /api/jobs/<job_id>/cancel` | 触发任务对应的 `threading.Event` 协作式取消 |
| `GET /api/jobs/<job_id>/download/<file_index>` | 下载单个已完成的 `.docx` 文件（RFC 5987 UTF-8 `Content-Disposition`） |
| `GET /api/jobs/<job_id>/download-all` | 使用 `SpooledTemporaryFile` 流式打包并下载该批量任务全部已完成的 `.docx`（`.zip`） |

---

## 3. 中间表示（`DocumentIR`）设计原理

`models.py` 刻意将数据模型划分为 **原始抽取层（Raw Layer）** 与 **语义文档层（IR Layer）** 两级结构：

```text
原始抽取层 (PDF 后端耦合)                  语义文档层 (完全后端无关)
─────────────────────────                 ──────────────────────────
RawPageData                               DocumentIR
 ├── fitz_page / pdfplumber_page           ├── metadata: DocumentMetadata
 ├── page_image_bytes                      └── pages: list[PageContent]
 └── text_blocks: list[RawTextBlock]            ├── width, height, margins, header/footer
      └── lines: list[RawLine]                  └── blocks: list[PageBlock]
           └── spans: list[RawSpan]                  ├── ParagraphBlock (spans: list[TextSpan])
               (含 rotation, opacity)                ├── TableBlock (cells: list[TableCell])
                                                     └── ImageBlock (data, ext, w, h, xref, content_hash)
```

### 为什么采用两级 IR 设计？

1. **提取与渲染彻底解耦**：`DocxBuilder` 仅消费 `DocumentIR`，不依赖 `fitz`、`pdfplumber` 或任何 OCR 库。未来如需新增输出格式（如 Markdown、HTML、EPUB），只需编写新的 Writer 消费同一个 `DocumentIR`，无需改动任何 PDF 解析或去水印逻辑。
2. **去水印与多源信息统一融合**：`RawSpan` 保留底层的 `rotation` 和 `opacity`，`ImageBlock` 保留 `xref` 和 `content_hash`，使 `WatermarkRemover` 能在原始层与媒体层完成高精度过滤；而过滤后的原生段落、表格、图片与 OCR 结果均归约到统一的 `PageBlock = Union[ParagraphBlock, TableBlock, ImageBlock]`，共享相同的 PDF Points（`1/72 in`，左上角原点）坐标系。
3. **跨平台单位与精度隔离**：所有几何计算在提取和分析阶段统一使用 `float` 类型的 PDF Points，仅在 `DocxBuilder` 落盘时通过 `pt_to_inches()` / `pt_to_emu()` / `dxa`（`pt * 20`）转换为 OOXML 单位，杜绝中间环节的多次换算累积误差。
4. **高可测试性**：纯 Python 单元测试可以直接构造 `RawPageData` 或 `DocumentIR` 验证去水印、版面分析、无框线表格检测与 `.docx` 生成逻辑，无需在轻量 CI 环境中依赖二进制 PDF 或 OCR 模型权重。

---

## 4. 扩展开发指南（Extension Guide）

### 4.1 添加自定义 OCR 后端

`OcrEngine`（位于 `src/pdf2word/extract/ocr_engine.py`）通过 `_probe_*` 与 `_run_*` 分离探测逻辑和推理逻辑，且所有识别结果最终归一化为 PDF 点坐标的 `_OcrLine(text, bbox, confidence)` 列表，复用内置的同行合并与段落聚类管线。

#### 方式 A：向 `OcrEngine` 注册新的内置后端（如 PaddleOCR / 云端 API）

1. **添加探测方法** `_probe_myocr()`：仅做惰性 `importlib.import_module(...)`，不可在模块顶层导入可选依赖。
2. **实现推理方法** `_run_myocr(self, image_bytes: bytes, scale: float) -> list[_OcrLine]`：
   - `image_bytes` 为 `options.ocr_dpi` 渲染（且可选经过 `clean_page_image_for_ocr` 清洗）得到的 PNG 字节流；
   - `scale = 72.0 / dpi`，用于将像素坐标转换为 PDF Points；
   - 可直接调用 `self._quad_to_bbox(polygon, scale)` 将四点多边形或四元组转为 `BBox`。
3. **接入探测顺序与分发分支**：在 `available_backend()` 和 `ocr_page()` 中按优先级加入 `"myocr"`。

```python
# 示例：继承 OcrEngine 在外部项目中扩展自定义后端（无需修改源码）
from pdf2word.extract.ocr_engine import OcrEngine, _OcrLine
from pdf2word.models import RawPageData, ParagraphBlock

class CustomApiOcrEngine(OcrEngine):
    def available_backend(self) -> str | None:
        return "custom_api"

    def ocr_page(self, raw_page: RawPageData) -> list[ParagraphBlock]:
        from pdf2word.extract.media_extractor import render_page_as_image
        dpi = max(72, int(self.options.ocr_dpi or 200))
        img_bytes = raw_page.page_image_bytes or render_page_as_image(raw_page.fitz_page, dpi=dpi)
        if self.options.remove_watermarks and self.options.watermark_clean_scanned:
            from pdf2word.extract.watermark_remover import WatermarkRemover
            img_bytes = WatermarkRemover(self.options).clean_page_image_for_ocr(img_bytes)
        scale = 72.0 / float(dpi)

        raw_lines: list[_OcrLine] = []
        for box_px, text, conf in call_my_ocr_service(img_bytes, self.options.ocr_lang):
            bbox = self._quad_to_bbox(box_px, scale)
            if bbox and text.strip():
                raw_lines.append(_OcrLine(text=text.strip(), bbox=bbox, confidence=conf))

        merged = self._merge_same_row_lines(raw_lines)
        page_w = raw_page.width or 595.28
        paragraphs = self._group_lines_into_paragraphs(merged, page_width=page_w)
        paragraphs.sort(key=lambda p: (p.bbox.y0 if p.bbox else 0.0, p.bbox.x0 if p.bbox else 0.0))
        return paragraphs
```

---

### 4.2 扩展自定义去水印规则或页面级提取器

#### 1. 扩展自定义水印判定规则

可继承 `WatermarkRemover` 覆写 `is_watermark_span()`（例如按正则匹配员工工号、时间戳或特定颜色），同时复用现有的跨页分析、批注过滤与图片去水印能力：

```python
import re
from pdf2word.extract.watermark_remover import WatermarkProfile, WatermarkRemover
from pdf2word.models import RawSpan

class EmployeeIdWatermarkRemover(WatermarkRemover):
    _EMP_RE = re.compile(r"\bEMP-\d{6}\b", re.IGNORECASE)

    def is_watermark_span(
        self,
        span: RawSpan,
        page_width: float,
        page_height: float,
        profile: WatermarkProfile | None = None,
    ) -> bool:
        if self._EMP_RE.search(span.text or ""):
            return True
        return super().is_watermark_span(span, page_width, page_height, profile=profile)
```

#### 2. 新增页面级提取器或 `DocumentIR` 后处理器

按照与 `TableExtractor` / `MediaExtractor` 相同的契约编写页面提取器（输入 `(RawPageData, ConversionOptions)`，输出 `list[PageBlock]`），在 `PdfToWordConverter.convert()` 中将其 `BBox` 并入 `exclude_bboxes` 并合并进 `_merge_blocks_reading_order()`；或直接对生成后的 `DocumentIR` 做后处理后再交由 `DocxBuilder` 渲染：

```python
from pdf2word.models import ConversionOptions, DocumentIR, ParagraphBlock
from pdf2word.writer.docx_builder import DocxBuilder

def normalize_headings(doc_ir: DocumentIR) -> DocumentIR:
    """示例：对抽取后的 DocumentIR 进行统一后处理。"""
    for page in doc_ir.pages:
        page.blocks = [
            blk for blk in page.blocks
            if not (isinstance(blk, ParagraphBlock) and not blk.text.strip())
        ]
    return doc_ir

DocxBuilder(ConversionOptions()).build(doc_ir, "output.docx")
```
