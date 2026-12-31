# Markdown 转换器 (MDConv)

一款基于 WPF 的 Markdown 编辑与预览工具，支持实时转换、多格式导出、深色主题和双向定位同步。

## 功能特性

- **实时预览** — 左侧编辑 Markdown，右侧通过 WebView2 实时渲染 HTML
- **增量转换** — 基于 `##` 标题分段，只转换变化部分，大文件编辑更流畅
- **自动转换** — 编辑完成后自动触发转换（300ms 防抖），无需手动操作
- **批量转换** — 待转换分段合并为一次引擎进程调用，避免逐段启动开销
- **分片渲染** — 使用 CSS `content-visibility` 优化大文档的渲染性能
- **高性能编辑** — 基于 AvalonEdit 的虚拟化渲染引擎，流畅处理大文本
- **多格式导出** — 支持导出为 Markdown (.md)、HTML (.html)、Word (.docx)
- **双主题** — 亮色「青瓷」/ 深色「深靛」一键切换，界面外壳与预览同步换色
- **Mermaid 图表** — ` ```mermaid ` 代码块在预览中直接渲染为流程图、时序图等 24 种图表，13.0 按需拆包随程序离线分发（不依赖网络），切换主题时按当前主题重绘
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
   - `<pre>`：`caretRangeFromPoint` 计算字符偏移 → 按 `\n` 分割得行号；mermaid 块固定为 `-1`（整块，不做行级细分）
   - `<td>/<th>`：查找所在 `<tr>` 在表格所有行中的索引
   - `<li>`：查找在父列表 `<li>` 集合中的索引
   - 含 `<br>` 的段落：TreeWalker 统计 `<br>` 数量
3. **回传 C#** — 通过 `chrome.webview.postMessage` 发送 JSON 四元组
4. **编辑器定位** — `NavigateEditorByPath()` 反向查询 `SectionLineMap` 得到目标字符偏移，选中对应行并滚动

### 关键设计决策

- **属性注入替代计数** — `HtmlGenerator.AddBlockOrdinals()` 在 C# 端为每个顶级块级元素注入 `data-block` 和 `data-heading` 属性，JS 直接读取而非自行遍历计数，彻底消除两侧计数不一致
- **段级行映射缓存** — `_lineMapCache` 以 `sectionIdx` 为键缓存 `SectionLineMap`，同一段在增量转换间内容不变，避免重复构建
- **代码块行级高亮** — `<pre>` 内通过 Range API + TreeWalker 收集与目标行字符区间相交的文本节点，逐个 `splitText` 后包裹为 `<span data-pre-line-highlight>`。转换引擎会把一行拆成多个内联 span，`surroundContents` 遇到跨元素边界必抛错，因此按文本节点切分；切换时按 `_lineHighlightSpans` 批量拆包清理，避免 DOM 污染累积
- **代码块单块计数** — 转换引擎给高亮代码块套 `<div class="sourceCode"><pre>`，`UnwrapSourceCodeDivs()` 剥掉外层 div，使 HTML 端「一个围栏 = 一个块」与编辑器端一致
- **Mermaid 整块定位** — mermaid 块按「一个整体」参与双向定位：编辑器侧块内每行都映射 `lineOrdinal = -1`，点击图时选中整个围栏；预览侧高亮落在 `<svg>` 本身（渲染失败退回 `<pre>`），既让底色贴合图框，又不必给 `pre` 加 `width:fit-content`（那会与 svg 的 `width:100%` 互相依赖，把图压小）
- **`<p>` 内行 span 包裹** — `WrapLineSpans()` 将 `<br>` 分割的每行包裹为 `<span data-line="N">`，使非代码块也能精确到行高亮

- **表格支持** — 宽表格自动横向滚动、表格行整行高亮、含数学公式的单元格定位
- **数学公式** — 支持 LaTeX 数学公式（行内 `$...$` 和块级 `$$...$$` / `\[...\]`），由转换引擎输出 MathML
- **任务列表** — 支持 `- [ ]` / `- [x]` 语法
- **图片支持** — 自动处理本地图片路径，支持相对路径和绝对路径、WebView2 虚拟主机映射
- **文件拖放** — 直接拖入 .md 文件到编辑器
- **命令行打开** — 支持命令行参数直接打开 .md 文件

## 系统要求

- Windows 10 及以上
- [Microsoft Edge WebView2 Runtime](https://go.microsoft.com/fwlink/?linkid=2124701)（如未安装，启动时会提示下载）
- 无需安装转换引擎：weavon 最小入口版已内嵌，首次运行时自动释放到 `%LOCALAPPDATA%\MDConv\`（约 6.6MB）

![主界面](https://github.com/xuyong73/MarkdownConverter/blob/main/MDConv.png)
