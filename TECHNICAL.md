# OCRdif 技术文档

## 1. 技术栈

OCRdif 当前版本主要使用以下技术：

| 类别 | 技术 |
| --- | --- |
| Web UI | Gradio Blocks |
| 文本抽取 | pypdf, python-docx, openpyxl, python-pptx |
| PDF 字符坐标 | pdfplumber |
| PDF 页面渲染 | Poppler `pdftoppm` |
| 差异算法 | Python `difflib.SequenceMatcher` |
| 数据建模 | dataclass |
| 结果打包 | zipfile |
| 前端交互 | Gradio HTML + inline JavaScript + CSS |

## 2. Gradio UI 技术方案

### 2.1 Blocks 布局

应用入口为：

```python
build_demo().launch(...)
```

UI 使用 `gr.Blocks` 搭建，主体是三栏结构：

```text
gr.Row.workspace
  gr.Column.left-panel
  gr.Column.main-panel
  gr.Column.right-panel
```

中间主区域使用 `gr.Tabs`：

```text
差异对比 (Diff View)
文件 A 预览与结果
文件 B 预览与结果
```

### 2.2 为什么使用 inline JavaScript

早期尝试使用 `demo.load(js=...)` 注入全局脚本，但在当前 Gradio 环境中执行不稳定。为了保证交互可靠，关键交互改为写在 HTML 元素的事件属性中，例如：

- `oninput`
- `onscroll`
- `onpointerdown`
- `onpointermove`
- `onmouseenter`
- `onmouseleave`

这样 Gradio 更新 HTML 后，交互逻辑会跟随 HTML 一起生效。

### 2.3 滚动性能优化

差异对比页曾出现卡顿，原因包括：

- `wheel` 事件被 JS 拦截。
- 全局 JS 和 inline JS 同时同步滚动。
- 滚动时反复重绘 SVG 连线。
- PDF 页面图片较大。

当前策略：

- 不再拦截 `wheel`，保留浏览器原生滚轮手感。
- 使用 `onscroll` 做轻量同步。
- 使用 `requestAnimationFrame` 合并同步更新。
- 取消连线，减少滚动期间计算。
- PDF 页面使用 `content-visibility: auto` 降低不可见页面渲染成本。

## 3. 文本抽取

统一入口：

```python
extract_text(path: Path) -> str
```

按文件后缀分发：

| 后缀 | 处理函数 |
| --- | --- |
| `.txt` | 直接读取文本 |
| `.docx` | `extract_docx_text` |
| `.pdf` | `extract_pdf_text` |
| `.xlsx` | `extract_xlsx_text` |
| `.pptx` | `extract_pptx_text` |

### 3.1 PDF 文本抽取

PDF 正文抽取当前使用 `pypdf`：

```python
from pypdf import PdfReader
reader = PdfReader(str(path))
page.extract_text()
```

抽取时会插入页分隔文本：

```text
--- 第 1 页 ---
...
```

这有利于调试，但也会参与 `SequenceMatcher` 的文本流，因此后续若要提高复杂文档的准确度，建议把“显示文本”和“比对文本”分离。

### 3.2 PDF 坐标抽取

PDF 高亮定位使用 `pdfplumber`：

```python
with pdfplumber.open(str(path)) as pdf:
    for page in pdf.pages:
        for char in page.chars:
            ...
```

`pdfplumber` 提供字符级坐标：

- `x0`
- `x1`
- `top`
- `bottom`
- `doctop`
- `text`

系统将 PDF 页面坐标映射到标准 A4 坐标系：

```text
width = 595
height = 842
```

这样后续渲染时可以统一转换为百分比定位。

## 4. 差异算法

### 4.1 差异生成

核心函数：

```python
build_diffs(text_a, text_b, options)
```

内部使用：

```python
SequenceMatcher(None, text_a, text_b, autojunk=False)
```

处理流程：

1. 获取 opcode。
2. 跳过 `equal`。
3. 对每段差异提取 `source_text` 和 `target_text`。
4. 使用 `classify_diff` 分类差异。
5. 构造 `DiffItem`。
6. 临时保存 `source_start` 和 `target_start`，供 PDF 坐标定位使用。

### 4.2 差异分类

当前主要分类包括：

- 一致
- 新增
- 删除
- 空格差异
- 修改

空格差异通过 `strip()` 后比较判断：

```python
if source.strip() == target.strip():
    return "空格差异"
```

### 4.3 估算坐标

非 PDF 或 PDF 坐标匹配失败时，使用估算坐标：

```python
estimate_text_box(text, start, end, row)
```

估算策略：

- 根据差异在文本中的起始位置估算列号。
- 根据差异序号估算行号。
- 根据差异字符数估算宽度。
- 限制最大宽度，避免整行高亮。

该策略只作为兜底，PDF 场景优先使用真实字符坐标。

## 5. PDF 高亮定位

### 5.1 问题背景

早期实现直接搜索差异文本，例如：

```text
8
6
B
```

这会导致短字符误匹配，因为同一个字符可能在页面出现多次。

例如真实样例中：

```text
ICBKCNBJ vs ICBKCN8J
2026 vs 2028
```

如果只搜 `8`，很容易命中错误位置。

### 5.2 当前解决方案

核心函数：

```python
refine_pdf_diff_boxes(path_a, path_b, diffs)
```

主要步骤：

1. 用 `pdfplumber` 生成 PDF 归一化字符流。
2. 对每条差异取其在原文本中的位置。
3. 取差异前后上下文。
4. 在 PDF 字符流中搜索“上下文 + 差异 + 上下文”。
5. 匹配成功后，只截取差异片段对应的字符坐标。
6. 将该坐标写回 `DiffItem.source_box` 和 `DiffItem.target_box`。

### 5.3 归一化字符流

函数：

```python
_pdf_char_stream(path)
```

输出：

```python
stream: str
boxes: list[tuple[int, list[list[int]]]]
```

其中：

- `stream` 是去除空白后的 PDF 字符串。
- `boxes` 与 `stream` 一一对应，保存每个字符的页码和坐标。

### 5.4 上下文匹配

函数：

```python
_context_pdf_box(pdf_stream, pdf_boxes, full_text, start, end)
```

匹配优先级：

1. 前 14 个上下文字符 + 差异文本 + 后 14 个上下文字符。
2. 前 18 个上下文字符 + 差异文本。
3. 差异文本 + 后 18 个上下文字符。
4. 仅差异文本。
5. 空格差异使用前后上下文边界定位。

这种策略比直接搜索差异字符更稳定。

### 5.5 空格差异定位

空格差异中 `source_text` 或 `target_text` 可能为空。此时无法给空字符本身找 bbox，所以使用边界定位：

```python
_thin_boundary_box(box)
```

它会在上下文边界生成一个窄高亮框，表示空格插入或删除的位置。

## 6. PDF 页面渲染

### 6.1 渲染工具

PDF 页面图像由 Poppler 的 `pdftoppm.exe` 生成：

```python
pdftoppm.exe -png -r 130 -f 1 -l {max_pages} input.pdf output_prefix
```

项目中 Poppler 路径：

```python
PDFTOPPM_EXE = Path.home() / ".cache" / "codex-runtimes" / ...
```

### 6.2 缓存策略

渲染缓存目录：

```text
work/pdf_previews/{stem}_{mtime_ns}_p{max_pages}/
```

其中：

- `stem`：文件名。
- `mtime_ns`：文件修改时间，避免旧文件缓存污染新文件。
- `p{max_pages}`：页数参数，避免 3 页缓存误复用到 5 页预览。

### 6.3 页级 overlay

高亮 overlay 按页分组：

```python
dict[int, str]
```

`render_pdf_pages_html` 渲染每页时，只插入该页对应的高亮 HTML。

这解决了多页 PDF 中高亮错页的问题。

## 7. 前端高亮交互

### 7.1 默认状态

差异对比页中高亮元素默认隐藏：

```css
.pdf-diff-mark {
  display: none;
}
```

文件 A/B 单独预览不传入差异标注，因此不会出现高亮。

### 7.2 右侧 hover 激活

右侧每条差异项生成：

```html
<article class="diff-item" data-diff-id="1" onmouseenter="..." onmouseleave="...">
```

鼠标悬停时：

1. 读取 `data-diff-id`。
2. 找到差异对比页中相同 id 的 A/B 高亮元素。
3. 只显示当前 id 的元素。
4. 添加 `active-diff-mark` 类。
5. 滚动到对应位置。

鼠标移开时：

1. 移除右侧 active 状态。
2. 隐藏所有高亮元素。
3. 清空连接层。

### 7.3 连线取消

当前版本取消连线：

- `.connector-layer` 设置为 `display: none`。
- hover 事件不再创建 SVG path。

取消原因：

- 用户更关注高亮准确度。
- 连线在复杂页面中容易产生视觉干扰。
- 减少滚动和 hover 时的重绘成本。

## 8. CSS 关键点

### 8.1 工作台

```css
body, .gradio-container {
  overflow: hidden !important;
}

.workspace {
  height: calc(100vh - 116px);
  overflow: hidden;
}
```

整体页面固定在一屏内，局部区域内部滚动。

### 8.2 侧栏滚动

```css
.side-scroll {
  height: 100% !important;
  overflow-y: auto !important;
}
```

解决 Gradio Column 自身 flex 压缩导致的“看起来设置了 overflow 但不能滚动”的问题。

### 8.3 PDF 滚动区

```css
.doc-scroll {
  overflow-y: scroll;
  overflow-x: auto;
  contain: strict;
  will-change: scroll-position;
}
```

`contain: strict` 用于降低滚动时的布局影响范围。

### 8.4 PDF 高亮块

```css
.pdf-diff-mark {
  position: absolute;
  display: none;
  border: 2px solid rgba(239, 68, 68, .92);
  background: rgba(239, 68, 68, .18);
}
```

激活状态：

```css
.pdf-diff-mark.active-diff-mark {
  display: inline-block;
  box-shadow: 0 0 0 5px rgba(239, 68, 68, .16);
}
```

## 9. 结果包技术实现

结果包使用标准库 `zipfile`：

```python
with zipfile.ZipFile(package_path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
    archive.writestr(...)
```

输出内容：

- Markdown 识别结果。
- JSON 结构结果。
- compare_summary.json。
- source_meta.json。

## 10. 性能注意事项

### 10.1 PDF 渲染

PDF 页面渲染是较重操作。当前通过缓存降低重复渲染成本。

影响性能的参数：

- PDF 页数。
- `pdftoppm` 分辨率，当前为 130 DPI。
- 页面中图片复杂度。

### 10.2 PDF 坐标定位

`pdfplumber` 读取字符坐标会增加处理时间，但能显著提升高亮准确度。

当前每次比对对 A/B PDF 各读取一次字符流，然后复用该字符流定位所有差异。

### 10.3 前端滚动

避免以下操作：

- 在 `wheel` 事件中做大量同步和绘图。
- 每次滚动都重建大量 SVG path。
- 一次性显示全部差异标注。

当前策略是按右侧 hover 单项显示，显著减少 DOM 和绘制压力。

## 11. 已知技术债

- `app.py` 过大，建议拆分模块。
- 部分旧中文字符串存在编码乱码。
- `SequenceMatcher` 对复杂段落重排仍不够鲁棒。
- PDF 文本抽取使用 `pypdf`，坐标定位使用 `pdfplumber`，二者文本流不完全一致，已通过归一化和上下文匹配缓解，但不是最终形态。
- 扫描版 PDF 需要 OCR 后才能获取可定位文字。
- Gradio 的全局 JS 注入不稳定，当前用 inline JS 保证可用性，但后续若迁移到独立前端，应改为组件化事件管理。

## 12. 后续技术路线

建议后续演进方向：

1. 接入 OCR 引擎，支持扫描 PDF 和图片。
2. 建立统一的 OCR/文本块数据结构，所有文件类型都输出同一套 block/line/char 坐标。
3. 用结构化坐标进行差异比对，而不是纯文本流比对。
4. 增加固定样例自动回归测试。
5. 拆分前后端，前端使用更可控的 Canvas/SVG 层实现高亮。
6. 对表格、页眉页脚、印章、签名、图片区域建立独立识别和忽略规则。
