# OCRdif 开发文档

## 1. 项目概述

OCRdif 是一个本地化文档差异识别与可视化比对工具，当前以 Gradio 单文件应用形式实现。系统支持上传标准文件 A 和比对文件 B，抽取文档正文，计算文字差异，生成可视化预览、右侧差异列表和可下载结果包。

本项目的目标不是比较文件名，而是比较文档中文字内容的差异，并在 PDF 原页面预览中尽量定位到具体差异片段。

当前版本重点覆盖：

- PDF、DOCX、XLSX、PPTX、TXT 文本抽取。
- PDF 原页面图像预览。
- 文件 A/B 原始预览。
- 差异对比页双栏同步滚动、拖拽、缩放。
- 右侧差异结果列表。
- 鼠标悬停右侧差异时，仅高亮当前差异片段。
- PDF 差异高亮使用真实 PDF 字符坐标优先定位。
- 结果包下载，包括 Markdown、JSON 和比对摘要。

## 2. 运行方式

### 2.1 安装依赖

```powershell
cd C:\Users\000000\Projects\OCRdif
.\install.bat
```

或手动安装：

```powershell
python -m pip install -r requirements.txt
```

### 2.2 启动服务

```powershell
cd C:\Users\000000\Projects\OCRdif
.\start.bat
```

启动后访问：

```text
http://127.0.0.1:7860
```

当前开发调试中也可直接运行：

```powershell
C:\Users\000000\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe app.py
```

## 3. 项目目录

```text
OCRdif/
  app.py             主应用，包含 UI、文本抽取、差异计算、PDF 预览和结果打包
  requirements.txt   Python 依赖
  install.bat        依赖安装脚本
  start.bat          启动脚本
  README.md          简要说明
  SPEC.md            原始规格说明
  ACCEPTANCE.md      原始验收说明
  outputs/           比对结果包输出目录
  work/              运行期工作目录
    selftest/        自测样例
    pdf_previews/    PDF 页面渲染缓存
```

## 4. 功能说明

### 4.1 文件上传

左侧面板提供两个上传入口：

- 原件 文件 A：作为基准文件。
- 比对稿 文件 B：作为待检测文件。

支持的后缀包括：

```text
.pdf, .png, .jpg, .jpeg, .jp2, .webp, .gif, .bmp, .tif, .tiff,
.docx, .pptx, .xlsx, .txt
```

当前图片文件会提示需要接入 OCR 引擎。也就是说，图片 OCR 入口已经预留，但当前可用的文字差异识别主要依赖可抽取文本的文件类型。

### 4.2 最大转换页数

最大转换页数用于控制 PDF 可视化预览渲染页数。此前 PDF 预览曾固定只渲染 3 页，现已修复为按照该参数渲染。

默认值：

```text
1000
```

### 4.3 差异对比

点击“开始识别与比对”后，系统执行以下流程：

1. 校验文件类型。
2. 抽取文件 A 和文件 B 的正文文本。
3. 使用 `SequenceMatcher` 生成字符级差异片段。
4. 对差异进行类型分类。
5. 对 PDF 差异尝试用 PDF 真实字符坐标修正高亮位置。
6. 生成双栏 PDF/文本可视化预览。
7. 生成右侧比对结果分析列表。
8. 生成文件 A/B 结果 zip 包。

### 4.4 文件 A/B 单独预览

“文件 A 预览与结果”和“文件 B 预览与结果”只展示对应文件的原始可视化和转换结果，不显示差异标注。

这个设计是为了避免用户在单文件预览中看到比对干扰信息。

### 4.5 右侧差异交互

右侧“比对结果分析”中的每条差异都带有交互：

- 默认状态：差异对比页不显示全部标注。
- 鼠标悬停某条差异：只显示这一条差异对应的高亮。
- 鼠标移开：高亮消失。
- 当前版本已取消两栏之间的连线，减少视觉干扰并提升流畅度。

### 4.6 PDF 高亮定位

当前 PDF 高亮定位策略：

1. 优先使用 `pdfplumber` 读取 PDF 字符级坐标。
2. 对每条差异提取上下文，而不是只搜索单个差异字符。
3. 在 PDF 字符流中匹配上下文。
4. 只取上下文中真正差异字符的局部坐标。
5. 如果无法匹配真实 PDF 坐标，则退回估算坐标。

该策略解决了短字符差异误定位问题，例如：

- `B` vs `8`
- `6` vs `8`
- `2026` vs `2028`

## 5. UI 布局

页面采用三栏工作台布局：

- 顶部：橙色品牌栏，标题为 OCRdif。
- 左侧：文件上传、页数设置、开始/清除按钮、结果包、解析状态。
- 中间：差异对比、文件 A 预览、文件 B 预览三个标签页。
- 右侧：比对结果分析和高级选项。

### 5.1 滚动策略

左右侧灰色面板使用内部滚动容器 `.side-scroll`，保证整体页面保持一屏布局，同时左侧和右侧内容可独立滚动。

差异对比页的左右 PDF 预览使用 `.sync-scroll`：

- 鼠标滚轮保留浏览器原生滚动。
- `onscroll` 事件按比例同步另一侧滚动位置。
- 支持鼠标拖拽 PDF 预览区域。

### 5.2 缩放策略

差异对比页提供“预览缩放”滑条：

```text
范围：50% 到 260%
默认：100%
```

放大端使用非线性曲线，使拖动到右侧时视觉变化更明显。

## 6. 数据输出

每次比对生成两个 zip：

- 文件 A 结果包
- 文件 B 结果包

结果包内容包括：

```text
file_a_result.md 或 file_b_result.md
file_a_structure.json 或 file_b_structure.json
compare_summary.json
source_meta.json
```

### 6.1 CompareResult

核心比对结果结构：

```python
CompareResult(
    task_id: str,
    status: str,
    elapsed_ms: int,
    raw_diff_count: int,
    ignored_diff_count: int,
    effective_diff_count: int,
    diffs: list[DiffItem],
    options: dict[str, Any],
)
```

### 6.2 DiffItem

单条差异结构：

```python
DiffItem(
    type: str,
    page_index: int,
    source_text: str,
    target_text: str,
    source_box: list[list[int]],
    target_box: list[list[int]],
    ignored: bool = False,
    ignore_reason: str | None = None,
)
```

坐标使用近似 A4 标准坐标系：

```text
宽度：595
高度：842
```

渲染到页面时再换算为百分比。

## 7. 当前限制

当前版本仍有一些限制：

- 图片 OCR 尚未真正接入。
- 扫描版 PDF 如果没有文本层，无法用 `pdfplumber` 做精准定位。
- DOCX/XLSX/PPTX 的可视化预览是文本化模拟，不是原版页面渲染。
- 差异算法当前基于 `SequenceMatcher`，复杂错行、段落重排和表格结构级差异仍有改进空间。
- 部分中文文案在旧文件中存在历史编码乱码，后续建议统一整理为 UTF-8。

## 8. 开发建议

### 8.1 近期可优化项

- 接入真正 OCR 引擎，支持图片和扫描 PDF。
- 将 `app.py` 拆分为模块：
  - `ui.py`
  - `extractors.py`
  - `diff_engine.py`
  - `pdf_render.py`
  - `packaging.py`
- 为 PDF 坐标定位增加单元测试。
- 增加固定样例回归测试。
- 清理旧缓存和输出文件策略。

### 8.2 回归测试建议

每次修改后至少执行：

```powershell
C:\Users\000000\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe -m py_compile app.py
```

使用固定样例测试：

```powershell
C:\Users\000000\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe -c "import app; r=app.run_compare('work/selftest/a.docx','work/selftest/b.docx',1000,'ch_lite','force',True,True,False,[],True,False,''); print(len(r)); print('diff-item' in r[5])"
```

使用真实 PDF 样例测试：

```powershell
C:\Users\000000\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe -c "import app; A=r'C:\Users\000000\Desktop\测试实例\测试实例\pdf\OCR差异测试合同-基准版.pdf'; B=r'C:\Users\000000\Desktop\测试实例\测试实例\pdf\OCR差异测试合同-差异版.pdf'; r=app.run_compare(A,B,1000,'ch_lite','force',True,True,False,[],True,False,''); print(r[5].count('diff-item'))"
```

## 9. 版本记录摘要

本轮主要迭代内容：

- 项目命名为 OCRdif。
- 修复启动脚本和 Python 环境问题。
- 修复 PDF 预览只显示 3 页的问题。
- 增加左右侧面板内部滚动。
- 优化差异对比页同步滚动和缩放。
- 文件 A/B 单独预览取消差异标注。
- 差异标注从全量展示改为右侧 hover 单项激活。
- 取消两侧连线。
- PDF 差异高亮从估算坐标升级为基于 `pdfplumber` 的上下文字符坐标匹配。
