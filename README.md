> **夸克网盘转存下载链接**：https://pan.quark.cn/s/824742f070bc

# Markdown / Word 转 PDF 工具 (Markdown & Word to PDF Tool)

[中文](#中文说明) | [English](#english)

---

## 中文说明

一个面向 Windows 10 / 11 的**单文件、零依赖、绿色便携**桌面转换工具（基于 C# WinForms + `.NET Framework 4.0` 编译）。

无需安装 Python、Node.js 或 Microsoft Office，单个 `.exe` 复制到任意 Windows 电脑即可双击运行。

### 主要功能

- **多格式支持**：批量或拖拽转换 `.md` / `.docx` / `.doc` 文件及整个文件夹，输出到原文件同目录。
- **双轨 Word 转换引擎**：
  - **原样保真模式**：自动按优先级调用 `Microsoft Word` → `WPS Office` → `LibreOffice`，100% 还原复杂表格、页眉页脚和 MathType 公式。
  - **统一重排模式**：无需 Office，直接解析 `.docx` 并套用统一的字号、边距、底纹与分页规则；自动读取 `<wp:extent>` 还原 Word 图片原尺寸。
- **多方言 Markdown 解析**：
  - 内置 4 套预设：`考研真题 / 讲义`、`Obsidian 笔记`、`标准 GFM (GitHub)`、`学术 / Pandoc`。
  - 支持 YAML 元数据卡片、Callout 提示框、双链 `[[...]]`、高亮 `==...==`、任务清单、脚注、本地图片 Base64 内嵌及 LaTeX 数学公式（KaTeX）。
  - 支持自定义 **多级标题识别规则**（正则/前缀/包含、层级偏移 `-2~+2`、去加粗匹配）。
  - 可调 **Markdown 图片最大宽度(%)**（默认 `80%`）与 **图片居中显示**。
- **自定义底纹、关键字与分页规则**：
  - 自动识别最高级原生标题居中并加下划线、次一级加底纹（规则标题不会抢占原生标题居中位置）。
  - 可选 **强制将最高级标题升级到一级 (H1) 显示**，以及 **在一级标题 (H1) 前强制分页**（跳过文首首个 H1）。
  - H1~H6 独立底纹开关、引用块/表头/斑马纹/代码底纹。
  - 自定义关键字规则支持 3 种作用模式：`关键字着色（行内）`、`整段底纹（开头匹配）`、`整行着色（包含即着色）`。
  - 自定义多行分页符（支持 HTML 标签如 `<div style="page-break-after: always;"></div>`）。
- **界面与教程**：
  - 3 套可即时切换皮肤：`石墨深色`、`经典浅色 (V8)`、`柔和雾灰`。
  - 内置面向新手的完整「使用教程」，且所有规则设置弹窗均支持右侧折叠展开「设置教程 ▸」。

### 下载使用

- **夸克网盘下载**：https://pan.quark.cn/s/824742f070bc
- **GitHub Releases**：前往本仓库的 **Releases** 页面下载最新的单文件 `.exe`，双击即可运行：
  - 中文版：`Markdown转PDF工具_v40.exe`
  - 英文版：`MarkdownWordToPDF_v40_EN.exe`

### 运行环境

- **系统**：Windows 10 / Windows 11（64 位）
- **Markdown 转 PDF / Word 重排模式**：需要本机安装 Microsoft Edge（Win10/11 默认自带）或 Google Chrome
- **Word 原样保真模式 / `.doc` 读取**：支持 Microsoft Word、WPS Office 或 LibreOffice（三选一）
- **Markdown 数学公式**：建议转换时保持联网以加载 KaTeX 渲染组件

### 从源码编译

本项目使用 Windows 自带的 `.NET Framework 4.0` 编译器（`csc.exe`），无需安装 Visual Studio：

```powershell
.\build.ps1
```

编译产物会输出到当前目录的 `Markdown转PDF工具.exe`。

### 配置保存位置

所有自定义参数与规则均保存在：

```text
%APPDATA%\MdToPdfApp\
```

### 开源协议

基于 [MIT License](LICENSE) 开源，欢迎自由使用与二次修改。

---

## English

A **single-file, zero-dependency, portable** Windows 10 / 11 desktop GUI converter built with C# WinForms and `.NET Framework 4.0`.

No Python, Node.js, or Microsoft Office installation required—just copy the single `.exe` to any Windows PC and double-click to run.

### Key Features

- **Multi-format Batch Conversion**: Convert `.md`, `.docx`, and `.doc` files or entire folders via drag-and-drop or file picker. Output PDFs are saved next to the source files.
- **Dual-track Word Conversion Engine**:
  - **Fidelity Mode (Native)**: Automatically invokes `Microsoft Word` → `WPS Office` → `LibreOffice` in priority order to preserve complex tables, headers/footers, and MathType equations.
  - **Reflow Mode**: Parses `.docx` directly without Office and applies unified typography, margins, shading, and pagination rules. Reads `<wp:extent>` to preserve original Word image dimensions.
- **Multi-dialect Markdown Parsing**:
  - 4 built-in presets: `Exam / Handout`, `Obsidian Notes`, `Standard GFM (GitHub)`, and `Academic / Pandoc`.
  - Supports YAML front-matter cards, Callouts, wikilinks `[[...]]`, highlights `==...==`, task lists, footnotes, local Base64 image embedding, and LaTeX math formulas via KaTeX.
  - Customizable **multi-level heading recognition rules** (regex / prefix / contains, level offset `-2` to `+2`, bold stripping).
  - Adjustable **Markdown image max width (%)** (default `80%`) and **center-aligned image** option.
- **Custom Shading, Keywords & Page Breaks**:
  - Automatically centers the highest native heading with an underline and shades the next level down (rule-inferred plain-text headings never override native heading centering).
  - Optional **force-promote top heading to H1** and **force page break before H1** (automatically skips the very first H1).
  - Independent H1–H6 shading toggles plus blockquote, table header, zebra striping, and code block shading.
  - Custom keyword rules with 3 modes: `Inline highlight`, `Whole paragraph (prefix match)`, and `Whole line (contains match)`.
  - Custom multi-line page breaks (including HTML tags such as `<div style="page-break-after: always;"></div>`).
- **UI & Built-in Guides**:
  - 3 live-switchable skins: `Dark Graphite`, `Classic Light (V8)`, and `Soft Fog Gray`.
  - Built-in beginner-friendly user guide, plus a collapsible right-side tutorial drawer (`设置教程 ▸`) inside every rule-settings dialog.

### Download

- **Quark Cloud Drive**: https://pan.quark.cn/s/824742f070bc
- **GitHub Releases**: Download the latest single-file `.exe` from the **Releases** page and run it directly:
  - Chinese Edition: `Markdown转PDF工具_v40.exe`
  - English Edition: `MarkdownWordToPDF_v40_EN.exe`

### Requirements

- **OS**: Windows 10 / Windows 11 (64-bit)
- **Markdown to PDF / Word Reflow Mode**: Microsoft Edge (pre-installed on Win10/11) or Google Chrome
- **Word Fidelity Mode / legacy `.doc` files**: Microsoft Word, WPS Office, or LibreOffice
- **Markdown Math Formulas**: Internet access recommended to load KaTeX during conversion

### Build from Source

Built with the built-in Windows `.NET Framework 4.0` compiler (`csc.exe`)—no Visual Studio required:

```powershell
.\build.ps1
```

The compiled executable will be generated as `Markdown转PDF工具.exe` in the current directory.

### Configuration Storage

All custom settings and rules are stored in:

```text
%APPDATA%\MdToPdfApp\
```

### License

Released under the [MIT License](LICENSE).
