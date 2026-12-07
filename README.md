# Markdown 转换器(MDConv)

一款基于 WPF 的 Markdown 编辑与预览工具，支持实时转换、多格式导出、深色主题和双向定位同步。

## 功能特性

- **实时预览** — 左侧编辑 Markdown，右侧通过 WebView2 实时渲染 HTML
- **增量转换** — 基于 `##` 标题分段，只转换变化部分，大文件编辑更流畅
- **自动转换** — 编辑完成后自动触发转换（300ms 防抖），无需手动操作
- **并行转换** — 全量转换时并行处理所有分段，充分利用多核 CPU
- **分片渲染** — 使用 CSS `content-visibility` 优化大文档的渲染性能
- **高性能编辑** — 基于 AvalonEdit 的虚拟化渲染引擎，流畅处理大文本
- **多格式导出** — 支持导出为 Markdown (.md)、HTML (.html)、Word (.docx)
- **深色主题** — 一键切换亮色/深色主题
- **双向定位** — 编辑器→预览（Ctrl+Q / 右键菜单 / 双击）和预览→编辑器（点击预览元素），基于结构路径精确定位到视口中央；转换进行中若光标所在分段已渲染仍可立即定位

## 定位原理

双向导航的核心是**结构路径四元组** `(sectionIdx, headingOrdinal, blockOrdinal, lineOrdinal)`，它将 Markdown 文档和 HTML 预览统一抽象为同一棵结构树：

```
文档
├── Section 0 (preamble / ## 标题前区域)          ← sectionIdx=0
│   ├── 块 0: <p> 段落内容                         ← blockOrdinal=0, lineOrdinal=0/1/...
│   └── 块 1: <pre> 代码块                        ← blockOrdinal=1, lineOrdinal=0/1/... (行级)
├── Section 1 (## 第一个标题)                      ← sectionIdx=1
│   ├── 标题: h2 "第一章"                          ← headingOrdinal=0, blockOrdinal=-1
│   ├── 块 0: <ul> 列表                           ← blockOrdinal=0, lineOrdinal=0/1/...
│   └── 块 1: <table> 表格                        ← blockOrdinal=1, lineOrdinal=0/1/... (行级)
└── Section 2 (## 第二个标题)                      ← sectionIdx=2
    ├── 标题: h2 "第二章"                          ← headingOrdinal=1, blockOrdinal=-1
    └── 块 0: <blockquote> 引用                    ← blockOrdinal=0
```

### 左→右：编辑器 → 预览

1. **确定段索引** — 通过 `GetSectionIndexAtCaret()` 二分查找光标所在的 `sectionIdx`（基于 `IncrementalConverter.ComputeSectionCharRanges` 的段字符范围）
2. **构建行映射** — 对该段文本调用 `BuildSectionLineMap()` 单次遍历，产出：
   - `Headings[]`：每个 `#` 标题行的字符偏移范围
   - `ContentOffsets[]` + `ContentBlockOrdinals[]` + `ContentLineOrdinals[]`：每行内容对应的块序号和块内行号
3. **计算路径** — `GetStructuralPath()` 将光标偏移映射为四元组（先查是否在标题行上，再在内容行中二分查找）
4. **JS 端执行** — C# 调用 `nav_byPath(sectionIdx, headingOrdinal, blockOrdinal, lineOrdinal)`，JS 通过 `[data-heading][data-block]` 属性选择器直接定位目标元素，再按 `lineOrdinal` 精确高亮子元素（表格行、列表项、代码行、`<span data-line>` 等）

### 右→左：预览 → 编辑器

1. **点击捕获** — JS 监听 `click` 事件，通过 `closest('[data-block]')` 向上查找最近的带属性祖先元素，读取 `data-heading` 和 `data-block`
2. **计算 lineOrdinal** — 根据被点击元素的标签类型用不同策略计算行号：
   - `<pre>`：`caretRangeFromPoint` 计算字符偏移 → 按 `\n` 分割得行号
   - `<td>/<th>`：查找所在 `<tr>` 在表格所有行中的索引
   - `<li>`：查找在父列表 `<li>` 集合中的索引
   - 含 `<br>` 的段落：TreeWalker 统计 `<br>` 数量
3. **回传 C#** — 通过 `chrome.webview.postMessage` 发送 JSON 四元组
4. **编辑器定位** — `NavigateEditorByPath()` 反向查询 `SectionLineMap` 得到目标字符偏移，选中对应行并滚动

### 关键设计决策

- **属性注入替代计数** — `HtmlGenerator.AddBlockOrdinals()` 在 C# 端为每个顶级块级元素注入 `data-block` 和 `data-heading` 属性，JS 直接读取而非自行遍历计数，彻底消除两侧计数不一致
- **段级行映射缓存** — `_lineMapCache` 以 `sectionIdx` 为键缓存 `SectionLineMap`，同一段在增量转换间内容不变，避免重复构建
- **代码块行级高亮** — `<pre>` 内通过 Range API + TreeWalker 映射字符偏移到 DOM 文本节点位置，用 `surroundContents` 包裹目标行为 `<span data-pre-line-highlight>` 实现单行高亮，切换时自动拆包清理避免 DOM 污染累积
- **`<p>` 内行 span 包裹** — `WrapLineSpans()` 将 `<br>` 分割的每行包裹为 `<span data-line="N">`，使非代码块也能精确到行高亮

- **表格支持** — 宽表格自动横向滚动、表格行整行高亮、含数学公式的单元格定位
- **数学公式** — 支持 LaTeX 数学公式（行内 `$...$` 和块级 `$$...$$` / `\[...\]`），通过 Pandoc MathML 转换
- **任务列表** — 支持 `- [ ]` / `- [x]` 语法
- **图片支持** — 自动处理本地图片路径，支持相对路径和绝对路径、WebView2 虚拟主机映射
- **文件拖放** — 直接拖入 .md 文件到编辑器
- **命令行打开** — 支持命令行参数直接打开 .md 文件

## 系统要求

- Windows 7 及以上
- [Microsoft Edge WebView2 Runtime](https://go.microsoft.com/fwlink/?linkid=2124701)（如未安装，启动时会提示下载）
- [Pandoc](https://pandoc.org/installing.html)（用于 Markdown 转换和 Word 导出）

## 快速开始

1. 安装 Pandoc 并确保 `pandoc` 命令在系统 PATH 中
2. 运行 `MDConv.exe`
3. 在左侧编辑器中输入或粘贴 Markdown 文本（自动实时预览）
4. 点击 **保存文件** 导出结果

### 命令行用法

```shell
MDConv.exe path/to/document.md
```

## 构建

```shell
dotnet build -c Release
```

输出路径：`bin\Release\net10.0-windows7.0\MDConv.dll`

## 技术栈

- **框架**: .NET 10 / WPF
- **编辑器**: AvalonEdit (ICSharpCode.AvalonEdit)
- **Markdown 渲染**: Pandoc CLI
- **预览引擎**: WebView2 (Microsoft Edge)
- **语言**: C#

## 项目结构

```
MarkdownConverter/
├── MainWindow.xaml           # 主窗口布局
├── MainWindow.xaml.cs        # 主窗口入口、状态管理、生命周期
├── MainWindow.Navigation.cs  # 双向导航：结构路径计算与编辑器↔预览定位
├── MainWindow.Conversion.cs  # 转换逻辑：增量/全量转换、WebView2 初始化与渲染
├── MainWindow.Editor.cs      # 编辑器操作：右键菜单、快捷键、文件操作、主题切换
├── Preview.js                # 预览端 JS（DOM 工具 + 结构路径导航 + 点击上报）
├── HtmlGenerator.cs          # HTML 生成、CSS 主题注入、块级属性注入、行 span 包裹
├── IncrementalConverter.cs   # 基于 ## 标题的分段增量转换缓存
├── ImagePathProcessor.cs     # 图片路径处理与安全检查
├── PandocConverter.cs        # Pandoc CLI 封装
├── ThemeManager.cs           # 主题颜色管理与 Brush 缓存
├── FileService.cs            # 文件读写、临时文件管理、导出
├── App.xaml.cs               # 应用程序入口
└── MarkdownConverter.csproj  # 项目配置
```

