from __future__ import annotations

import html
import json
import base64
import subprocess
import time
import uuid
import zipfile
from dataclasses import asdict, dataclass
from difflib import SequenceMatcher
from pathlib import Path
from typing import Any

try:
    import gradio as gr
except ModuleNotFoundError as exc:
    raise SystemExit("Gradio is not installed. Run install.bat first.") from exc


BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / "outputs"
WORK_DIR = BASE_DIR / "work"
PDFTOPPM_EXE = (
    Path.home()
    / ".cache"
    / "codex-runtimes"
    / "codex-primary-runtime"
    / "dependencies"
    / "native"
    / "poppler"
    / "Library"
    / "bin"
    / "pdftoppm.exe"
)
ALLOWED_SUFFIXES = [
    ".pdf",
    ".png",
    ".jpg",
    ".jpeg",
    ".jp2",
    ".webp",
    ".gif",
    ".bmp",
    ".tif",
    ".tiff",
    ".docx",
    ".pptx",
    ".xlsx",
    ".txt",
]
STAGES = ["准备请求", "检查服务", "提交任务", "排队", "解析中", "整理输出", "下载结果", "完成"]


@dataclass
class DiffItem:
    type: str
    page_index: int
    source_text: str
    target_text: str
    source_box: list[list[int]]
    target_box: list[list[int]]
    ignored: bool = False
    ignore_reason: str | None = None


@dataclass
class CompareResult:
    task_id: str
    status: str
    elapsed_ms: int
    raw_diff_count: int
    ignored_diff_count: int
    effective_diff_count: int
    diffs: list[DiffItem]
    options: dict[str, Any]


def esc(value: Any) -> str:
    return html.escape(str(value), quote=True)


def display_diff_value(value: Any) -> str:
    text = "" if value is None else str(value)
    return "『空格』" if text == "" or text.isspace() else text


def validate_file(file_obj: Any, label: str) -> Path:
    if not file_obj:
        raise gr.Error(f"请先上传{label}")
    path = Path(file_obj.name if hasattr(file_obj, "name") else str(file_obj))
    if path.suffix.lower() not in ALLOWED_SUFFIXES:
        raise gr.Error(f"{label}类型不支持：{path.suffix or '未知'}")
    return path


def extract_text(path: Path) -> str:
    suffix = path.suffix.lower()
    if suffix == ".txt":
        return path.read_text(encoding="utf-8", errors="ignore")
    if suffix == ".docx":
        return extract_docx_text(path)
    if suffix == ".pdf":
        return extract_pdf_text(path)
    if suffix == ".xlsx":
        return extract_xlsx_text(path)
    if suffix == ".pptx":
        return extract_pptx_text(path)
    if suffix in {".png", ".jpg", ".jpeg", ".jp2", ".webp", ".gif", ".bmp", ".tif", ".tiff"}:
        raise gr.Error("图片文件需要接入 OCR 引擎后才能识别文字差异，当前版本不会再用文件名代替正文。")
    raise gr.Error(f"暂不支持从 {suffix or '未知类型'} 中抽取正文文本")


def extract_docx_text(path: Path) -> str:
    try:
        from docx import Document

        document = Document(str(path))
        paragraphs = [paragraph.text for paragraph in document.paragraphs if paragraph.text.strip()]
        table_lines: list[str] = []
        for table in document.tables:
            for row in table.rows:
                cells = [cell.text.strip() for cell in row.cells if cell.text.strip()]
                if cells:
                    table_lines.append("\t".join(cells))
        return "\n".join(paragraphs + table_lines).strip()
    except Exception as exc:
        raise gr.Error(f"DOCX 正文抽取失败：{exc}") from exc


def extract_pdf_text(path: Path) -> str:
    try:
        from pypdf import PdfReader

        reader = PdfReader(str(path))
        page_texts = []
        for page_index, page in enumerate(reader.pages):
            text = page.extract_text() or ""
            if text.strip():
                page_texts.append(f"--- 第 {page_index + 1} 页 ---\n{text.strip()}")
        text = "\n\n".join(page_texts).strip()
        if not text:
            raise gr.Error("PDF 未抽取到可解析文本。若这是扫描件或图片 PDF，需要接入 OCR 引擎后再比对。")
        return text
    except gr.Error:
        raise
    except Exception as exc:
        raise gr.Error(f"PDF 正文抽取失败：{exc}") from exc


def extract_xlsx_text(path: Path) -> str:
    try:
        from openpyxl import load_workbook

        workbook = load_workbook(filename=str(path), read_only=True, data_only=True)
        lines: list[str] = []
        for sheet in workbook.worksheets:
            lines.append(f"--- 工作表：{sheet.title} ---")
            for row in sheet.iter_rows(values_only=True):
                values = [str(value).strip() for value in row if value is not None and str(value).strip()]
                if values:
                    lines.append("\t".join(values))
        return "\n".join(lines).strip()
    except Exception as exc:
        raise gr.Error(f"XLSX 正文抽取失败：{exc}") from exc


def extract_pptx_text(path: Path) -> str:
    try:
        from pptx import Presentation

        presentation = Presentation(str(path))
        lines: list[str] = []
        for slide_index, slide in enumerate(presentation.slides, start=1):
            slide_lines = []
            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text.strip():
                    slide_lines.append(shape.text.strip())
            if slide_lines:
                lines.append(f"--- 第 {slide_index} 页 ---")
                lines.extend(slide_lines)
        return "\n".join(lines).strip()
    except Exception as exc:
        raise gr.Error(f"PPTX 正文抽取失败：{exc}") from exc


def classify_diff(source: str, target: str) -> str:
    if (source or target) and not (source + target).strip():
        return "空格差异"
    if source.replace(" ", "") == target.replace(" ", ""):
        return "空格差异"
    if not source:
        return "新增"
    if not target:
        return "删除"
    return "修改"


def make_options(
    max_pages: int,
    ocr_language: str,
    ocr_mode: str,
    table_enable: bool,
    formula_enable: bool,
    image_analysis_enable: bool,
    ignore_items: list[str],
    detect_spaces: bool,
    ignore_spaces: bool,
    ignore_chars: str,
) -> dict[str, Any]:
    return {
        "max_pages": max_pages,
        "ocr_language": ocr_language,
        "ocr_mode": ocr_mode,
        "table_enable": table_enable,
        "formula_enable": formula_enable,
        "image_analysis_enable": image_analysis_enable,
        "ignore_items": ignore_items,
        "detect_spaces": detect_spaces,
        "ignore_spaces": ignore_spaces,
        "ignore_chars": ignore_chars,
    }


def get_ignore_reason(diff_type: str, source: str, target: str, options: dict[str, Any]) -> str | None:
    if diff_type == "空格差异" and options["ignore_spaces"]:
        return "忽略所有空格差异"
    ignore_chars = set(options["ignore_chars"])
    combined = source + target
    if combined and ignore_chars and all(char in ignore_chars for char in combined):
        return "命中特殊字符忽略集"
    return None


def estimate_text_box(text: str, start: int, end: int, row: int) -> list[list[int]]:
    line_start = text.rfind("\n", 0, start) + 1
    column = max(0, start - line_start)
    value_len = max(1, end - start)
    char_width = 7
    line_width = 352
    x = 88 + min(line_width - 12, (column % 48) * char_width)
    width = max(10, min(92, value_len * char_width + 8))
    if x + width > 452:
        width = max(10, 452 - x)
    y = 120 + row * 38
    return [[x, y], [x + width, y], [x + width, y + 24], [x, y + 24]]


def build_diffs(text_a: str, text_b: str, options: dict[str, Any]) -> list[DiffItem]:
    matcher = SequenceMatcher(None, text_a, text_b, autojunk=False)
    diffs: list[DiffItem] = []
    row = 0
    for tag, a0, a1, b0, b1 in matcher.get_opcodes():
        if tag == "equal":
            continue
        source = text_a[a0:a1]
        target = text_b[b0:b1]
        diff_type = classify_diff(source, target)
        reason = get_ignore_reason(diff_type, source, target, options)
        diffs.append(
            DiffItem(
                type=diff_type,
                page_index=0,
                source_text=source,
                target_text=target,
                source_box=estimate_text_box(text_a, a0, a1, row),
                target_box=estimate_text_box(text_b, b0, b1, row),
                ignored=reason is not None,
                ignore_reason=reason,
            )
        )
        setattr(diffs[-1], "source_start", a0)
        setattr(diffs[-1], "target_start", b0)
        row += 1
    if diffs:
        return diffs
    return [
        DiffItem(
            type="一致",
            page_index=0,
            source_text="未发现有效差异",
            target_text="未发现有效差异",
            source_box=[[88, 120], [440, 120], [440, 144], [88, 144]],
            target_box=[[88, 120], [440, 120], [440, 144], [88, 144]],
            ignored=True,
            ignore_reason="两份文档在当前规则下无差异",
        )
    ]


def _pdf_match_to_box(match: dict[str, Any], page: Any) -> list[list[int]]:
    x0 = float(match.get("x0", 0))
    x1 = float(match.get("x1", x0 + 6))
    top = float(match.get("top", 0))
    bottom = float(match.get("bottom", top + 10))
    width = float(getattr(page, "width", 595) or 595)
    height = float(getattr(page, "height", 842) or 842)
    sx = 595 / width
    sy = 842 / height
    return [
        [int(x0 * sx), int(top * sy)],
        [int(x1 * sx), int(top * sy)],
        [int(x1 * sx), int(bottom * sy)],
        [int(x0 * sx), int(bottom * sy)],
    ]


def _search_pdf_diff_boxes(path: Path, values: list[str]) -> list[tuple[int, list[list[int]]] | None]:
    results: list[tuple[int, list[list[int]]] | None] = [None] * len(values)
    if path.suffix.lower() != ".pdf":
        return results
    try:
        import re
        import pdfplumber

        cursor = (-1, -1.0, -1.0)
        used: set[tuple[int, int]] = set()
        with pdfplumber.open(str(path)) as pdf:
            for value_index, value in enumerate(values):
                snippet = (value or "").strip()
                if not snippet:
                    continue
                snippet = snippet[:80]
                candidates: list[tuple[int, float, float, int, dict[str, Any], Any]] = []
                pattern = re.escape(snippet)
                for page_index, page in enumerate(pdf.pages):
                    try:
                        matches = page.search(pattern, regex=True, case=True, return_chars=True)
                    except Exception:
                        matches = []
                    for match_index, match in enumerate(matches):
                        key = (page_index, match_index)
                        if key in used:
                            continue
                        top = float(match.get("top", 0))
                        x0 = float(match.get("x0", 0))
                        candidates.append((page_index, top, x0, match_index, match, page))
                if not candidates:
                    continue
                after_cursor = [item for item in candidates if (item[0], item[1], item[2]) >= cursor]
                chosen = (after_cursor or candidates)[0]
                used.add((chosen[0], chosen[3]))
                cursor = (chosen[0], chosen[1], chosen[2])
                results[value_index] = (chosen[0], _pdf_match_to_box(chosen[4], chosen[5]))
    except Exception:
        return results
    return results


def _norm_pdf_text(value: str) -> str:
    return "".join(char for char in value if not char.isspace())


def _pdf_char_stream(path: Path) -> tuple[str, list[tuple[int, list[list[int]]]]]:
    try:
        import pdfplumber
    except Exception:
        return "", []
    chars: list[tuple[int, float, float, str, list[list[int]]]] = []
    try:
        with pdfplumber.open(str(path)) as pdf:
            for page_index, page in enumerate(pdf.pages):
                width = float(getattr(page, "width", 595) or 595)
                height = float(getattr(page, "height", 842) or 842)
                sx = 595 / width
                sy = 842 / height
                for char in page.chars:
                    text = str(char.get("text", ""))
                    if not text or text.isspace():
                        continue
                    x0 = float(char.get("x0", 0)) * sx
                    x1 = float(char.get("x1", x0 + 6)) * sx
                    top = float(char.get("top", 0)) * sy
                    bottom = float(char.get("bottom", top + 10)) * sy
                    box = [[int(x0), int(top)], [int(x1), int(top)], [int(x1), int(bottom)], [int(x0), int(bottom)]]
                    chars.append((page_index, float(char.get("doctop", top)), float(char.get("x0", x0)), text, box))
    except Exception:
        return "", []
    chars.sort(key=lambda item: (item[0], round(item[1], 1), item[2]))
    stream = "".join(item[3] for item in chars)
    boxes = [(item[0], item[4]) for item in chars]
    return stream, boxes


def _raw_to_norm_index(text: str, raw_index: int) -> int:
    return len(_norm_pdf_text(text[:raw_index]))


def _combined_box(boxes: list[list[list[int]]]) -> list[list[int]]:
    xs = [point[0] for box in boxes for point in box]
    ys = [point[1] for box in boxes for point in box]
    return [[min(xs), min(ys)], [max(xs), min(ys)], [max(xs), max(ys)], [min(xs), max(ys)]]


def _thin_boundary_box(box: list[list[int]], before: bool = False) -> list[list[int]]:
    xs = [point[0] for point in box]
    ys = [point[1] for point in box]
    x = min(xs) if not before else max(xs)
    return [[x - 2, min(ys)], [x + 2, min(ys)], [x + 2, max(ys)], [x - 2, max(ys)]]


def _context_pdf_box(
    pdf_stream: str,
    pdf_boxes: list[tuple[int, list[list[int]]]],
    full_text: str,
    start: int,
    end: int,
) -> tuple[int, list[list[int]]] | None:
    if not pdf_stream or not pdf_boxes:
        return None
    value_norm = _norm_pdf_text(full_text[start:end])
    norm_start = _raw_to_norm_index(full_text, start)
    norm_end = _raw_to_norm_index(full_text, end)
    norm_full = _norm_pdf_text(full_text)
    before = norm_full[max(0, norm_start - 24) : norm_start]
    after = norm_full[norm_end : norm_end + 24]
    attempts: list[tuple[str, int, int]] = []
    if before and after:
        attempts.append((before[-14:] + value_norm + after[:14], len(before[-14:]), len(value_norm)))
    if before:
        attempts.append((before[-18:] + value_norm, len(before[-18:]), len(value_norm)))
    if after:
        attempts.append((value_norm + after[:18], 0, len(value_norm)))
    if value_norm:
        attempts.append((value_norm, 0, len(value_norm)))
    else:
        attempts.append((before[-16:] + after[:16], len(before[-16:]), 0))

    for pattern, offset, value_len in attempts:
        if not pattern:
            continue
        found = pdf_stream.find(pattern)
        if found < 0:
            continue
        char_start = found + offset
        char_end = char_start + value_len
        if value_len <= 0:
            boundary_index = min(char_start, len(pdf_boxes) - 1)
            page, box = pdf_boxes[boundary_index]
            return page, _thin_boundary_box(box)
        span = pdf_boxes[char_start:char_end]
        if not span:
            continue
        page = span[0][0]
        same_page_boxes = [box for item_page, box in span if item_page == page]
        if same_page_boxes:
            return page, _combined_box(same_page_boxes)
    return None


def refine_pdf_diff_boxes(path_a: Path, path_b: Path, diffs: list[DiffItem]) -> None:
    source_stream, source_boxes = _pdf_char_stream(path_a)
    target_stream, target_boxes = _pdf_char_stream(path_b)
    source_text = extract_text(path_a) if source_stream else ""
    target_text = extract_text(path_b) if target_stream else ""
    for index, diff in enumerate(diffs):
        source_start = int(getattr(diff, "source_start", 0))
        target_start = int(getattr(diff, "target_start", 0))
        source = _context_pdf_box(source_stream, source_boxes, source_text, source_start, source_start + len(diff.source_text))
        target = _context_pdf_box(target_stream, target_boxes, target_text, target_start, target_start + len(diff.target_text))
        if source:
            diff.page_index = source[0]
            diff.source_box = source[1]
        if target:
            diff.page_index = target[0]
            diff.target_box = target[1]


def status_html(active: int, failed: bool = False) -> str:
    nodes = []
    for index, stage in enumerate(STAGES + ["失败"]):
        class_name = "stage"
        if failed and stage == "失败":
            class_name += " fail"
        elif index <= active and stage != "失败":
            class_name += " done"
        nodes.append(f"<span class='{class_name}'>{esc(stage)}</span>")
    return "<div class='status-grid'>" + "".join(nodes) + "</div>"


def diff_marks_html(diffs: list[DiffItem], side: str, linked: bool = False) -> str:
    marks = []
    for index, diff in enumerate(diffs[:20], start=1):
        if diff.type == "一致":
            continue
        value = diff.source_text if side == "a" else diff.target_text
        data = f" data-diff-id='{index}' data-side='{side}'" if linked else ""
        title = esc(f"#{index} {diff.type}: {display_diff_value(value)}")
        marks.append(f"<span class='floating-mark'{data}>#{index} {esc(diff.type)}：{esc(display_diff_value(value))}</span>")
    return "".join(marks)


def pdf_overlay_marks_html(diffs: list[DiffItem], side: str, linked: bool = False) -> str:
    marks = []
    for index, diff in enumerate(diffs[:12], start=1):
        if diff.type == "一致":
            continue
        value = diff.source_text if side == "a" else diff.target_text
        data = f" data-diff-id='{index}' data-side='{side}'" if linked else ""
        top = 12 + ((index - 1) % 10) * 7
        left = 7 if side == "a" else 52
        marks.append(
            f"<span class='pdf-diff-mark' style='top:{top}%;left:{left}%;'{data}>"
            f"<b>#{index}</b> {esc(diff.type)}：{esc(display_diff_value(value))}"
            "</span>"
        )
    return "".join(marks)


def render_pdf_pages_html(path: Path, max_pages: int = 1000, overlay_html: str | dict[int, str] = "") -> str:
    if not PDFTOPPM_EXE.exists():
        return "<div class='pdf-error'>未找到 PDF 渲染工具 pdftoppm，无法显示 PDF 原页面。</div>"
    max_pages = max(1, int(max_pages or 1))
    preview_dir = WORK_DIR / "pdf_previews" / f"{path.stem}_{path.stat().st_mtime_ns}_p{max_pages}"
    preview_dir.mkdir(parents=True, exist_ok=True)
    prefix = preview_dir / "page"
    existing = sorted(preview_dir.glob("page-*.png"))
    if len(existing) < max_pages:
        command = [
            str(PDFTOPPM_EXE),
            "-png",
            "-r",
            "130",
            "-f",
            "1",
            "-l",
            str(max_pages),
            str(path),
            str(prefix),
        ]
        completed = subprocess.run(command, capture_output=True, text=True, timeout=60)
        if completed.returncode != 0:
            reason = completed.stderr.strip() or completed.stdout.strip() or "未知错误"
            return f"<div class='pdf-error'>PDF 页面渲染失败：{esc(reason)}</div>"
        existing = sorted(preview_dir.glob("page-*.png"))
    if not existing:
        return "<div class='pdf-error'>PDF 未生成可预览页面。</div>"
    pages = []
    for page_index, image_path in enumerate(existing[:max_pages], start=1):
        encoded = base64.b64encode(image_path.read_bytes()).decode("ascii")
        page_overlay_html = overlay_html.get(page_index - 1, "") if isinstance(overlay_html, dict) else overlay_html
        overlay = f"<div class='pdf-overlay'>{page_overlay_html}</div>" if page_overlay_html else ""
        pages.append(
            "<figure class='pdf-page'><div class='pdf-page-body'>"
            f"<img src='data:image/png;base64,{encoded}' alt='PDF 第 {page_index} 页'>"
            f"{overlay}</div>"
            f"<figcaption>第 {page_index} 页</figcaption>"
            "</figure>"
        )
    return "".join(pages)


def paper_body_html(
    text: str,
    diffs: list[DiffItem],
    side: str,
    linked: bool = False,
    path: Path | None = None,
    max_pages: int = 1000,
) -> str:
    if path and path.suffix.lower() == ".pdf":
        overlays = pdf_overlay_marks_html(diffs, side, linked)
        return f"<div class='paper pdf-paper'>{render_pdf_pages_html(path, max_pages=max_pages, overlay_html=overlays)}</div>"
    content = text.strip() or "等待上传文件后生成预览。"
    safe = esc(content)
    lines = [safe[index : index + 42] for index in range(0, min(len(safe), 1200), 42)] or [safe]
    paragraphs = "".join(f"<p>{line}</p>" for line in lines)
    return f"<div class='paper'>{paragraphs}{diff_marks_html(diffs, side, linked)}</div>"


def paper_html(text: str, diffs: list[DiffItem], side: str, path: Path | None = None, max_pages: int = 1000) -> str:
    return f"<div class='page-shell'>{paper_body_html(text, diffs, side, path=path, max_pages=max_pages)}</div>"


def diff_compare_html(
    text_a: str,
    text_b: str,
    diffs: list[DiffItem],
    path_a: Path | None = None,
    path_b: Path | None = None,
    max_pages: int = 1000,
) -> str:
    zoom_attr = (
        "oninput=\"const r=this.closest('.diff-visual');"
        "const raw=this.value/100;"
        "const s=raw>=1?1+Math.pow(raw-1,1.25):raw;"
        "r.querySelectorAll('.sync-scroll .paper').forEach(p=>{"
        "p.style.width=(s*100)+'%';"
        "p.style.maxWidth='none';"
        "p.style.setProperty('--doc-scale',s);"
        "});"
        "r.querySelectorAll('.sync-scroll').forEach(e=>{e.scrollTop=e.scrollTop;e.scrollLeft=e.scrollLeft;});\""
    )
    scroll_attrs = (
        "onscroll=\"if(this.dataset.syncing==='1'){return;}const root=this.closest('.diff-visual');"
        "cancelAnimationFrame(this._ocrSyncRaf||0);this._ocrSyncRaf=requestAnimationFrame(()=>{"
        "const r=root;const x=this.scrollLeft/Math.max(1,this.scrollWidth-this.clientWidth);"
        "const y=this.scrollTop/Math.max(1,this.scrollHeight-this.clientHeight);"
        "r.querySelectorAll('.sync-scroll').forEach(e=>{if(e!==this){e.dataset.syncing='1';"
        "e.scrollLeft=x*Math.max(1,e.scrollWidth-e.clientWidth);"
        "e.scrollTop=y*Math.max(1,e.scrollHeight-e.clientHeight);"
        "requestAnimationFrame(()=>e.dataset.syncing='0');}});});\" "
        "onpointerdown=\"window._ocrdifDrag={root:this.closest('.diff-visual'),x:event.clientX,y:event.clientY,"
        "starts:Array.from(this.closest('.diff-visual').querySelectorAll('.sync-scroll')).map(e=>[e,e.scrollTop,e.scrollLeft])};"
        "this.setPointerCapture(event.pointerId);this.closest('.diff-visual').classList.add('dragging-doc');event.preventDefault();\" "
        "onpointermove=\"if(window._ocrdifDrag&&window._ocrdifDrag.root===this.closest('.diff-visual')){"
        "const dx=event.clientX-window._ocrdifDrag.x;const dy=event.clientY-window._ocrdifDrag.y;"
        "cancelAnimationFrame(window._ocrdifDrag.raf||0);window._ocrdifDrag.raf=requestAnimationFrame(()=>{"
        "window._ocrdifDrag.starts.forEach(v=>{v[0].dataset.syncing='1';v[0].scrollTop=v[1]-dy;v[0].scrollLeft=v[2]-dx;requestAnimationFrame(()=>v[0].dataset.syncing='0');});});event.preventDefault();}\" "
        "onpointerup=\"if(window._ocrdifDrag){window._ocrdifDrag.root.classList.remove('dragging-doc');window._ocrdifDrag=null;}\" "
        "onpointercancel=\"if(window._ocrdifDrag){window._ocrdifDrag.root.classList.remove('dragging-doc');window._ocrdifDrag=null;}\""
    )
    return (
        "<div class='diff-visual'>"
        "<div class='diff-toolbar-line'>"
        "<span>文档可视化对比</span>"
        f"<label>预览缩放 <input class='diff-zoom' type='range' min='50' max='260' value='100' step='5' {zoom_attr}></label>"
        "</div>"
        "<div class='diff-stage'>"
        "<svg class='connector-layer'></svg>"
        "<section class='doc-panel'>"
        "<div class='preview-title'>标准文件 (A)</div>"
        f"<div class='doc-scroll sync-scroll' {scroll_attrs}>{paper_body_html(text_a, diffs, 'a', linked=True, path=path_a, max_pages=max_pages)}</div>"
        "</section>"
        "<section class='doc-panel'>"
        "<div class='preview-title'>比对文件 (B)</div>"
        f"<div class='doc-scroll sync-scroll' {scroll_attrs}>{paper_body_html(text_b, diffs, 'b', linked=True, path=path_b, max_pages=max_pages)}</div>"
        "</section>"
        "</div>"
        "</div>"
    )


def diff_item_hover_attrs() -> str:
    enter = (
        "const id=this.dataset.diffId;"
        "document.querySelectorAll('.diff-item').forEach(i=>i.classList.toggle('active',i.dataset.diffId===id));"
        "document.querySelectorAll('.diff-visual').forEach(r=>{"
        "r.querySelectorAll('[data-diff-id][data-side]').forEach(m=>{const on=m.dataset.diffId===id;"
        "m.classList.toggle('active-diff-mark',on);"
        "m.style.display=on?(m.classList.contains('floating-mark')?'block':'inline-block'):'none';});"
        "const a=r.querySelector('[data-side=&quot;a&quot;][data-diff-id=&quot;'+id+'&quot;]');"
        "const svg=r.querySelector('.connector-layer');const st=r.querySelector('.diff-stage');"
        "if(a){a.scrollIntoView({block:'center',inline:'nearest',behavior:'smooth'});}"
        "if(svg)svg.innerHTML='';"
        "});"
    )
    leave = (
        "document.querySelectorAll('.diff-item').forEach(i=>i.classList.remove('active'));"
        "document.querySelectorAll('.diff-visual').forEach(r=>{"
        "r.querySelectorAll('[data-diff-id][data-side]').forEach(m=>{m.classList.remove('active-diff-mark');m.style.display='none';});"
        "const svg=r.querySelector('.connector-layer');if(svg)svg.innerHTML='';"
        "});"
    )
    return f'onmouseenter="{enter}" onmouseleave="{leave}"'


def diff_list_html(result: CompareResult | None) -> str:
    if result is None:
        return "<p class='ok'>两份文档在所选忽略项下暂无差异。</p>"
    rows = [
        (
            f"<p class='ok'>发现 {result.effective_diff_count} 项有效差异，"
            f"原始差异 {result.raw_diff_count} 项，忽略 {result.ignored_diff_count} 项。</p>"
        )
    ]
    for index, diff in enumerate(result.diffs, start=1):
        rows.append(
            f"<article class='diff-item' data-diff-id='{index}' {diff_item_hover_attrs()}>"
            f"<strong>#{index} {esc(diff.type)} · 第 {diff.page_index + 1} 页</strong>"
            f"<p>A：{esc(display_diff_value(diff.source_text))}</p>"
            f"<p>B：{esc(display_diff_value(diff.target_text))}</p>"
            + (f"<p>忽略原因：{esc(diff.ignore_reason)}</p>" if diff.ignored and diff.ignore_reason else "")
            + "</article>"
        )
    return "".join(rows)


def markdown_result(path: Path, text: str, title: str) -> str:
    display_text = text.strip() or f"{path.stem} 暂无可抽取文本，等待接入 OCR 引擎。"
    return f"# {title}\n\n**来源文件：** `{path.name}`\n\n## 识别文本\n\n{display_text}\n"


def json_result(path: Path, text: str, side: str, options: dict[str, Any]) -> str:
    payload = {
        "file": {"side": side, "name": path.name, "suffix": path.suffix.lower()},
        "page_index": 0,
        "blocks": [
            {
                "block_id": f"{side.lower()}-p0-b0",
                "line_id": f"{side.lower()}-p0-l0",
                "text": text,
                "confidence": 0.98 if text else 0.0,
                "box": [[88, 120], [440, 120], [440, 144], [88, 144]],
                "block_type": "body",
                "tags": ["local-preview"],
            }
        ],
        "options": options,
    }
    return json.dumps(payload, ensure_ascii=False, indent=2)


def export_pdf_images(source: Path, max_pages: int = 1000) -> list[Path]:
    if source.suffix.lower() != ".pdf" or not PDFTOPPM_EXE.exists():
        return []
    max_pages = max(1, int(max_pages or 1))
    image_dir = WORK_DIR / "package_images" / f"{source.stem}_{source.stat().st_mtime_ns}_p{max_pages}"
    image_dir.mkdir(parents=True, exist_ok=True)
    existing = sorted(image_dir.glob("page-*.png"))
    if len(existing) >= max_pages:
        return existing[:max_pages]
    prefix = image_dir / "page"
    command = [
        str(PDFTOPPM_EXE),
        "-png",
        "-r",
        "160",
        "-f",
        "1",
        "-l",
        str(max_pages),
        str(source),
        str(prefix),
    ]
    completed = subprocess.run(command, capture_output=True, text=True, timeout=90)
    if completed.returncode != 0:
        return []
    return sorted(image_dir.glob("page-*.png"))[:max_pages]


def build_content_list(path: Path, text: str, image_names: list[str]) -> list[dict[str, Any]]:
    content: list[dict[str, Any]] = []
    cleaned = text.strip()
    if cleaned:
        content.append(
            {
                "type": "text",
                "page_idx": 0,
                "text": cleaned,
                "source": path.name,
            }
        )
    for index, image_name in enumerate(image_names):
        content.append(
            {
                "type": "image",
                "page_idx": index,
                "img_path": image_name,
                "source": path.name,
            }
        )
    return content


def write_package(
    task_id: str,
    side: str,
    source: Path,
    markdown: str,
    json_text: str,
    result: CompareResult,
    max_pages: int = 1000,
) -> str:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    package_path = OUTPUT_DIR / f"{task_id}_{side}.zip"
    base_name = source.stem
    image_paths = export_pdf_images(source, max_pages=max_pages)
    image_names = [f"images/{path.name}" for path in image_paths]
    structure = json.loads(json_text)
    compare_summary = asdict(result)
    content_list = build_content_list(source, structure.get("blocks", [{}])[0].get("text", ""), image_names)
    source_meta = {"name": source.name, "suffix": source.suffix.lower(), "size": source.stat().st_size}
    middle_payload = {
        "source": source_meta,
        "side": side,
        "task_id": task_id,
        "structure": structure,
        "content_list": content_list,
        "compare_summary": compare_summary,
    }
    model_payload = {
        "task_id": task_id,
        "side": side,
        "file": source_meta,
        "parser": "local-text-layer",
        "ocr_service": None,
        "diff_engine": "difflib.SequenceMatcher",
        "visual_locator": "pdfplumber",
    }
    with zipfile.ZipFile(package_path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        archive.writestr(f"{base_name}.md", markdown)
        archive.writestr(f"{base_name}_content_list.json", json.dumps(content_list, ensure_ascii=False, indent=2))
        archive.writestr(f"{base_name}_middle.json", json.dumps(middle_payload, ensure_ascii=False, indent=2))
        archive.writestr(f"{base_name}_model.json", json.dumps(model_payload, ensure_ascii=False, indent=2))
        archive.writestr(f"{side}_result.md", markdown)
        archive.writestr(f"{side}_structure.json", json_text)
        archive.writestr("compare_summary.json", json.dumps(compare_summary, ensure_ascii=False, indent=2))
        archive.writestr("source_meta.json", json.dumps(source_meta, ensure_ascii=False, indent=2))
        if source.suffix.lower() == ".pdf":
            archive.write(source, f"{base_name}_origin.pdf")
            archive.write(source, f"{base_name}_layout.pdf")
            archive.write(source, f"{base_name}_span.pdf")
        else:
            archive.write(source, f"{base_name}_origin{source.suffix.lower()}")
        for image_path, image_name in zip(image_paths, image_names):
            archive.write(image_path, image_name)
    return str(package_path)


def safe_preview_text(file_obj: Any, label: str) -> str:
    if not file_obj:
        return f"等待上传{label}后生成预览。"
    try:
        return extract_text(validate_file(file_obj, label))
    except Exception as exc:
        return f"{label}预览暂不可用：{exc}"


def live_previews(file_a: Any, file_b: Any, max_pages: int = 1000) -> tuple[str, str, str]:
    path_a = Path(file_a.name if file_a and hasattr(file_a, "name") else str(file_a)) if file_a else None
    path_b = Path(file_b.name if file_b and hasattr(file_b, "name") else str(file_b)) if file_b else None
    text_a = safe_preview_text(file_a, "文件 A")
    text_b = safe_preview_text(file_b, "文件 B")
    return (
        diff_compare_html(text_a, text_b, [], path_a, path_b, max_pages=max_pages),
        paper_html(text_a, [], "a", path_a, max_pages=max_pages),
        paper_html(text_b, [], "b", path_b, max_pages=max_pages),
    )


def run_compare(
    file_a: Any,
    file_b: Any,
    max_pages: int,
    ocr_language: str,
    ocr_mode: str,
    table_enable: bool,
    formula_enable: bool,
    image_analysis_enable: bool,
    ignore_items: list[str],
    detect_spaces: bool,
    ignore_spaces: bool,
    ignore_chars: str,
) -> tuple[Any, ...]:
    started = time.perf_counter()
    path_a = validate_file(file_a, "文件 A")
    path_b = validate_file(file_b, "文件 B")
    options = make_options(
        max_pages,
        ocr_language,
        ocr_mode,
        table_enable,
        formula_enable,
        image_analysis_enable,
        ignore_items,
        detect_spaces,
        ignore_spaces,
        ignore_chars,
    )
    text_a = extract_text(path_a)
    text_b = extract_text(path_b)
    diffs = build_diffs(text_a, text_b, options)
    refine_pdf_diff_boxes(path_a, path_b, diffs)
    raw = len([diff for diff in diffs if diff.type != "一致"])
    ignored = len([diff for diff in diffs if diff.ignored and diff.type != "一致"])
    result = CompareResult(
        task_id=f"cmp_{time.strftime('%Y%m%d_%H%M%S')}_{uuid.uuid4().hex[:6]}",
        status="done",
        elapsed_ms=int((time.perf_counter() - started) * 1000),
        raw_diff_count=raw,
        ignored_diff_count=ignored,
        effective_diff_count=max(raw - ignored, 0),
        diffs=diffs,
        options=options,
    )
    md_a = markdown_result(path_a, text_a, "文件 A 转换结果")
    md_b = markdown_result(path_b, text_b, "文件 B 转换结果")
    json_a = json_result(path_a, text_a, "A", options)
    json_b = json_result(path_b, text_b, "B", options)
    package_a = write_package(result.task_id, "file_a", path_a, md_a, json_a, result, max_pages=max_pages)
    package_b = write_package(result.task_id, "file_b", path_b, md_b, json_b, result, max_pages=max_pages)
    done_message = f"Done: {result.elapsed_ms} ms · {result.task_id}"
    preview_a = paper_html(text_a, [], "a", path_a, max_pages=max_pages)
    preview_b = paper_html(text_b, [], "b", path_b, max_pages=max_pages)
    diff_preview = diff_compare_html(text_a, text_b, diffs, path_a, path_b, max_pages=max_pages)
    return (
        status_html(len(STAGES) - 1),
        status_html(len(STAGES) - 1),
        f"<p class='message'>{esc(done_message)}</p>",
        f"<p class='message'>{esc(done_message)}</p>",
        diff_preview,
        diff_list_html(result),
        package_a,
        package_b,
        preview_a,
        md_a,
        md_a,
        json_a,
        preview_b,
        md_b,
        md_b,
        json_b,
    )


def clear_all() -> tuple[Any, ...]:
    empty_status = status_html(-1)
    empty_a = paper_html("上传文件 A 后显示识别结果。", [], "a")
    empty_b = paper_html("上传文件 B 后显示识别结果。", [], "b")
    return (
        None,
        None,
        empty_status,
        empty_status,
        "<p class='message'>等待文件上传。</p>",
        "<p class='message'>等待文件上传。</p>",
        diff_compare_html("等待上传文件后生成预览。", "等待上传文件后生成预览。", []),
        diff_list_html(None),
        None,
        None,
        empty_a,
        "",
        "",
        "{}",
        empty_b,
        "",
        "",
        "{}",
    )


CSS = """
html, body {
  height: 100%;
}
body, .gradio-container {
  background: radial-gradient(circle at top left, #1d1a17 0, #101012 34%, #0c0c0f 100%) !important;
  color: #f6f7fb !important;
  font-family: "Microsoft YaHei", "PingFang SC", Arial, sans-serif !important;
  overflow: hidden !important;
}
.gradio-container { max-width: none !important; padding: 10px 18px 18px !important; }
.brand {
  height: 68px;
  min-height: 68px;
  width: 100%;
  box-sizing: border-box;
  margin: 0 0 10px;
  border-radius: 8px;
  display: grid;
  place-items: center;
  background: linear-gradient(135deg, #ff8225 0%, #f97316 100%);
  color: white;
  font-size: 28px;
  line-height: 1;
  font-weight: 800;
  letter-spacing: 0;
  overflow: visible;
  flex: 0 0 auto;
  text-shadow: 0 2px 4px rgba(0,0,0,.2);
  box-shadow: 0 10px 30px rgba(249, 115, 22, .18);
}
.workspace {
  gap: 20px !important;
  align-items: stretch !important;
  height: calc(100vh - 128px);
  min-height: 0;
  overflow: hidden;
}
.left-panel, .right-panel {
  border: 1px solid #3a3a43;
  border-radius: 8px;
  background: linear-gradient(180deg, #1a1a1f, #141417);
  padding: 10px;
  box-shadow: inset 0 1px 0 rgba(255,255,255,.04), 0 12px 30px rgba(0,0,0,.2);
  height: calc(100vh - 128px);
  max-height: calc(100vh - 128px);
  min-height: 0;
  overflow-y: hidden;
  overflow-x: hidden;
  overscroll-behavior: contain;
  scrollbar-width: thin;
  scrollbar-color: #555861 #17171a;
}
.side-scroll {
  height: 100% !important;
  max-height: 100% !important;
  min-height: 0 !important;
  overflow-y: auto !important;
  overflow-x: hidden !important;
  padding-right: 4px;
  padding-bottom: 120px;
  overscroll-behavior: contain;
  scrollbar-width: thin;
  scrollbar-color: #555861 #17171a;
}
.side-scroll > * {
  flex: 0 0 auto !important;
}
.side-scroll::-webkit-scrollbar {
  width: 10px;
}
.side-scroll::-webkit-scrollbar-thumb {
  background: #555861;
  border-radius: 999px;
  border: 2px solid #17171a;
}
.side-scroll::-webkit-scrollbar-track {
  background: #17171a;
}
.result-list {
  display: block;
  min-height: 84px;
  border: 1px solid #2f3038;
  border-radius: 6px;
  background: #121216;
  padding: 10px;
}
.left-panel > *, .right-panel > * {
  flex: 0 0 auto !important;
}
.left-panel .block,
.left-panel .form,
.right-panel .block,
.right-panel .form {
  flex-shrink: 0 !important;
}
.right-panel .prose,
.right-panel .markdown,
.right-panel .gradio-html {
  flex-shrink: 0 !important;
}
.left-panel::-webkit-scrollbar,
.right-panel::-webkit-scrollbar,
.doc-scroll::-webkit-scrollbar {
  width: 10px;
  height: 10px;
}
.left-panel::-webkit-scrollbar-thumb,
.right-panel::-webkit-scrollbar-thumb,
.doc-scroll::-webkit-scrollbar-thumb {
  background: #555861;
  border-radius: 999px;
  border: 2px solid #17171a;
}
.left-panel::-webkit-scrollbar-track,
.right-panel::-webkit-scrollbar-track,
.doc-scroll::-webkit-scrollbar-track {
  background: #17171a;
}
.main-panel {
  min-width: 620px;
  height: calc(100vh - 128px);
  max-height: calc(100vh - 128px);
  min-height: 0;
  overflow: hidden;
}
.block, .form {
  background: #19191d !important;
  border-color: #3a3a43 !important;
  border-radius: 8px !important;
}
button.primary {
  background: #f05a12 !important;
  color: white !important;
  border: 0 !important;
}
button { border-radius: 4px !important; }
input, textarea, select {
  border-radius: 6px !important;
}
.status-grid {
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 8px 14px;
  padding: 10px;
  border: 1px solid #303038;
  border-radius: 5px;
  background: #111114;
}
.stage { color: #b7bac8; font-size: 12px; }
.stage::before {
  content: "";
  display: inline-block;
  width: 7px;
  height: 7px;
  margin-right: 6px;
  border-radius: 50%;
  background: #555861;
}
.stage.done { color: #fff; }
.stage.done::before { background: #27d17f; }
.stage.fail::before { background: #ff5164; }
.message {
  color: #9fd0ff;
  font-family: Consolas, monospace;
  font-size: 12px;
}
.doc-grid { gap: 28px !important; }
.preview-title { font-weight: 800; margin-bottom: 10px; }
.diff-visual {
  position: relative;
  min-height: 620px;
}
.diff-toolbar-line {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 16px;
  margin-bottom: 12px;
  color: #f6f7fb;
  font-weight: 800;
  padding: 10px 12px;
  border: 1px solid #2f3038;
  border-radius: 8px;
  background: #17171b;
}
.diff-toolbar-line label {
  display: flex;
  align-items: center;
  gap: 8px;
  color: #b7bac8;
  font-size: 12px;
  font-weight: 600;
}
.diff-toolbar-line input {
  width: 150px;
  accent-color: #f97316;
}
.diff-stage {
  position: relative;
  display: grid;
  grid-template-columns: minmax(260px, 1fr) minmax(260px, 1fr);
  gap: 34px;
}
.doc-panel {
  min-width: 0;
}
.doc-scroll {
  height: calc(100vh - 255px);
  min-height: 360px;
  overflow-y: scroll;
  overflow-x: auto;
  overscroll-behavior: contain;
  padding: 22px 24px 44px;
  border: 3px solid #e7e8ec;
  border-radius: 8px;
  background: #eef0f4;
  scroll-behavior: auto;
  cursor: grab;
  user-select: none;
  contain: strict;
  will-change: scroll-position;
  box-shadow: 0 16px 36px rgba(0,0,0,.24);
}
.dragging-doc .doc-scroll {
  cursor: grabbing;
}
.doc-scroll .paper {
  transform-origin: top left;
  transition: width .18s ease, font-size .18s ease;
  --doc-scale: 1;
  width: 100%;
  max-width: none;
}
.connector-layer {
  position: absolute;
  inset: 32px 0 0 0;
  width: 100%;
  height: calc(100% - 32px);
  pointer-events: none;
  z-index: 4;
  overflow: visible;
  display: none;
}
.connector-layer path {
  fill: none;
  stroke: #ef4444;
  stroke-width: 1.5;
  stroke-linecap: round;
  opacity: .88;
  filter: drop-shadow(0 1px 2px rgba(0,0,0,.2));
}
.page-shell {
  min-height: 510px;
  padding: 28px 26px 48px;
  border: 3px solid #e7e8ec;
  border-radius: 8px;
  background: #f0f1f4;
  box-shadow: 0 16px 36px rgba(0,0,0,.22);
}
.paper {
  min-height: 430px;
  padding: 42px;
  background: #fff;
  color: #111;
  overflow: hidden;
  box-shadow: 0 1px 2px rgba(0, 0, 0, .08);
}
.paper p { margin: 0 0 13px; font-size: calc(12px * var(--doc-scale, 1)); line-height: 2; }
.pdf-paper {
  padding: 18px;
  background: #e9eaee;
}
.pdf-page {
  position: relative;
  margin: 0 0 18px;
  padding: 10px;
  background: #fff;
  box-shadow: 0 2px 10px rgba(0, 0, 0, .18);
  border-radius: 3px;
  content-visibility: auto;
  contain-intrinsic-size: 820px 1160px;
}
.pdf-page-body {
  position: relative;
}
.pdf-page img {
  display: block;
  width: 100%;
  height: auto;
}
.pdf-page figcaption {
  margin-top: 8px;
  color: #6b7280;
  font-size: 12px;
  text-align: center;
}
.pdf-overlay {
  position: absolute;
  inset: 0;
  pointer-events: none;
}
.pdf-diff-mark {
  position: absolute;
  display: none;
  min-width: 10px;
  min-height: 16px;
  padding: 0;
  border: 2px solid rgba(239, 68, 68, .92);
  border-radius: 4px;
  background: rgba(239, 68, 68, .18);
  color: #fff;
  box-shadow: 0 0 0 3px rgba(239, 68, 68, .12);
}
.pdf-diff-mark b {
  position: absolute;
  top: -14px;
  left: 50%;
  transform: translateX(-50%);
  min-width: 14px;
  height: 14px;
  border-radius: 999px;
  background: #ef4444;
  color: white;
  font-size: 9px;
  line-height: 14px;
  text-align: center;
}
.pdf-diff-mark.active-diff-mark {
  display: inline-block;
  border-color: #ef4444;
  background: rgba(239, 68, 68, .22);
  box-shadow: 0 0 0 5px rgba(239, 68, 68, .16), 0 0 24px rgba(239, 68, 68, .34);
  animation: activePulse .8s ease-in-out infinite alternate;
}
.pdf-diff-mark.active-diff-mark::after {
  content: "";
  position: absolute;
  inset: -5px;
  border: 1px dashed rgba(239, 68, 68, .8);
  border-radius: 7px;
  pointer-events: none;
}
.pdf-error {
  padding: 20px;
  border: 1px dashed #c2410c;
  border-radius: 4px;
  background: #fff7ed;
  color: #9a3412;
  font-size: 13px;
}
.floating-mark {
  display: none;
  margin: 8px 0;
  padding: 3px 6px;
  border-left: 3px solid #ff5164;
  background: rgba(255, 81, 100, .12);
  color: #8b1020;
  font-size: 12px;
  scroll-margin: 120px;
}
.doc-scroll .floating-mark {
  background: rgba(255, 122, 26, .14);
  border-left-color: #ff7a1a;
  font-size: calc(12px * var(--doc-scale, 1));
}
.doc-scroll .floating-mark.active-diff-mark {
  padding: 8px 10px;
  border-left-width: 5px;
  border-color: #f97316;
  background: linear-gradient(90deg, rgba(254, 240, 138, .95), rgba(255, 247, 237, .96));
  color: #713f12;
  outline: 3px solid rgba(250, 204, 21, .38);
  box-shadow: 0 0 0 4px rgba(250, 204, 21, .22), 0 8px 22px rgba(124, 45, 18, .18);
  animation: activePulse .9s ease-in-out infinite alternate;
}
@keyframes activePulse {
  from { transform: translateY(0); }
  to { transform: translateY(-1px); }
}
.ok { color: #f4f6a6; font-size: 13px; line-height: 1.8; }
.ok::before { content: "✓ "; color: #27d17f; font-weight: 800; }
.diff-item {
  margin-top: 8px;
  padding: 10px;
  border: 1px solid #3a3a43;
  border-radius: 4px;
  background: #19191d;
  overflow-wrap: anywhere;
  cursor: default;
  transition: border-color .12s ease, background-color .12s ease, transform .12s ease;
}
.diff-item.active,
.diff-item:hover {
  border-color: #ff7a1a;
  background: #221b15;
}
.diff-item strong { color: #ff7a1a; }
.diff-item p { margin: 6px 0 0; color: #b7bac8; font-size: 12px; }
.code-scroll textarea { min-height: 360px !important; font-family: Consolas, monospace !important; }
"""


JS = """
() => {
  if (window.__ocrDiffSyncInstalled) return;
  window.__ocrDiffSyncInstalled = true;

  const roots = () => Array.from(document.querySelectorAll('.diff-visual'));
  const scrollersOf = (root) => Array.from(root.querySelectorAll('.sync-scroll'));

  const drawConnectors = (root) => {
    const svg = root.querySelector('.connector-layer');
    if (!svg) return;
    svg.innerHTML = '';
    const stage = root.querySelector('.diff-stage');
    if (!stage) return;
    const stageBox = stage.getBoundingClientRect();
    const ids = new Set(
      Array.from(root.querySelectorAll('[data-diff-id]')).map((node) => node.getAttribute('data-diff-id')),
    );
    ids.forEach((id) => {
      const a = root.querySelector(`[data-side="a"][data-diff-id="${id}"]`);
      const b = root.querySelector(`[data-side="b"][data-diff-id="${id}"]`);
      if (!a || !b) return;
      const ar = a.getBoundingClientRect();
      const br = b.getBoundingClientRect();
      if (ar.bottom < stageBox.top || ar.top > stageBox.bottom || br.bottom < stageBox.top || br.top > stageBox.bottom) {
        return;
      }
      const x1 = ar.right - stageBox.left + 4;
      const y1 = ar.top + ar.height / 2 - stageBox.top;
      const x2 = br.left - stageBox.left - 4;
      const y2 = br.top + br.height / 2 - stageBox.top;
      const mid = Math.max(36, (x2 - x1) / 2);
      const path = document.createElementNS('http://www.w3.org/2000/svg', 'path');
      path.setAttribute('d', `M ${x1} ${y1} C ${x1 + mid} ${y1}, ${x2 - mid} ${y2}, ${x2} ${y2}`);
      svg.appendChild(path);
    });
  };

  const applyZoom = (root) => {
    const zoom = root.querySelector('.diff-zoom');
    const raw = Number(zoom?.value || 100) / 100;
    const scale = raw >= 1 ? 1 + Math.pow(raw - 1, 1.25) : raw;
    root.dataset.zoom = String(scale);
    root.querySelectorAll('.sync-scroll .paper').forEach((paper) => {
      paper.style.transform = 'none';
      paper.style.width = `${scale * 100}%`;
      paper.style.minHeight = '430px';
      paper.style.setProperty('--doc-scale', String(scale));
    });
    requestAnimationFrame(() => drawConnectors(root));
  };

  const syncByRatio = (source) => {
    const root = source.closest('.diff-visual');
    if (!root || root.dataset.syncing === '1') return;
    const scrollers = scrollersOf(root);
    const maxTop = Math.max(1, source.scrollHeight - source.clientHeight);
    const maxLeft = Math.max(1, source.scrollWidth - source.clientWidth);
    const topRatio = source.scrollTop / maxTop;
    const leftRatio = source.scrollLeft / maxLeft;
    root.dataset.syncing = '1';
    scrollers.forEach((target) => {
      if (target === source) return;
      target.scrollTop = topRatio * Math.max(1, target.scrollHeight - target.clientHeight);
      target.scrollLeft = leftRatio * Math.max(1, target.scrollWidth - target.clientWidth);
    });
    root.dataset.syncing = '0';
    requestAnimationFrame(() => drawConnectors(root));
  };

  const syncByWheel = (source, deltaY, deltaX) => {
    const root = source.closest('.diff-visual');
    if (!root) return;
    const scrollers = scrollersOf(root);
    root.dataset.syncing = '1';
    scrollers.forEach((target) => {
      target.scrollTop += deltaY;
      target.scrollLeft += deltaX;
    });
    root.dataset.syncing = '0';
    requestAnimationFrame(() => drawConnectors(root));
  };

  let dragState = null;

  const install = () => {
    roots().forEach((root) => {
      applyZoom(root);
      setTimeout(() => drawConnectors(root), 80);
      setTimeout(() => drawConnectors(root), 300);
    });
  };

  document.addEventListener('wheel', (event) => {
    const source = event.target.closest?.('.sync-scroll');
    if (!source) return;
    event.preventDefault();
    syncByWheel(source, event.deltaY, event.deltaX);
  }, { capture: true, passive: false });

  document.addEventListener('pointerdown', (event) => {
    const source = event.target.closest?.('.sync-scroll');
    if (!source || event.button !== 0) return;
    const root = source.closest('.diff-visual');
    if (!root) return;
    dragState = {
      root,
      startX: event.clientX,
      startY: event.clientY,
      starts: scrollersOf(root).map((scroll) => ({
        scroll,
        top: scroll.scrollTop,
        left: scroll.scrollLeft,
      })),
    };
    root.classList.add('dragging-doc');
    event.preventDefault();
  }, { capture: true });

  document.addEventListener('pointermove', (event) => {
    if (!dragState) return;
    const dx = event.clientX - dragState.startX;
    const dy = event.clientY - dragState.startY;
    dragState.root.dataset.syncing = '1';
    dragState.starts.forEach(({ scroll, top, left }) => {
      scroll.scrollTop = top - dy;
      scroll.scrollLeft = left - dx;
    });
    dragState.root.dataset.syncing = '0';
    requestAnimationFrame(() => drawConnectors(dragState.root));
    event.preventDefault();
  }, { capture: true });

  const endDrag = () => {
    if (!dragState) return;
    dragState.root.classList.remove('dragging-doc');
    dragState = null;
  };
  document.addEventListener('pointerup', endDrag, { capture: true });
  document.addEventListener('pointercancel', endDrag, { capture: true });

  document.addEventListener('scroll', (event) => {
    const source = event.target;
    if (!(source instanceof HTMLElement) || !source.classList.contains('sync-scroll')) return;
    syncByRatio(source);
  }, { capture: true, passive: true });

  document.addEventListener('input', (event) => {
    const zoom = event.target;
    if (!(zoom instanceof HTMLInputElement) || !zoom.classList.contains('diff-zoom')) return;
    const root = zoom.closest('.diff-visual');
    if (root) applyZoom(root);
  }, { capture: true });

  window.addEventListener('resize', () => roots().forEach((root) => drawConnectors(root)));
  install();
  const observer = new MutationObserver(() => install());
  observer.observe(document.body, { childList: true, subtree: true });
}
"""


LIGHT_JS = """
() => {
  if (window.__ocrDiffConnectorInstalled) return;
  window.__ocrDiffConnectorInstalled = true;

  const roots = () => Array.from(document.querySelectorAll('.diff-visual'));

  const drawConnectors = (root) => {
    const svg = root.querySelector('.connector-layer');
    const stage = root.querySelector('.diff-stage');
    if (!svg || !stage) return;
    svg.innerHTML = '';
    const activeId = root.dataset.activeDiff;
    if (!activeId) return;
    const stageBox = stage.getBoundingClientRect();
    const ids = [activeId];
    ids.forEach((id) => {
      const a = root.querySelector(`[data-side="a"][data-diff-id="${id}"]`);
      const b = root.querySelector(`[data-side="b"][data-diff-id="${id}"]`);
      if (!a || !b) return;
      const ar = a.getBoundingClientRect();
      const br = b.getBoundingClientRect();
      if (ar.bottom < stageBox.top || ar.top > stageBox.bottom || br.bottom < stageBox.top || br.top > stageBox.bottom) return;
      const x1 = ar.right - stageBox.left + 4;
      const y1 = ar.top + ar.height / 2 - stageBox.top;
      const x2 = br.left - stageBox.left - 4;
      const y2 = br.top + br.height / 2 - stageBox.top;
      const mid = Math.max(36, (x2 - x1) / 2);
      const path = document.createElementNS('http://www.w3.org/2000/svg', 'path');
      path.setAttribute('d', `M ${x1} ${y1} C ${x1 + mid} ${y1}, ${x2 - mid} ${y2}, ${x2} ${y2}`);
      svg.appendChild(path);
    });
  };

  const schedule = (root) => {
    if (!root || root._ocrConnectorWaiting) return;
    root._ocrConnectorWaiting = true;
    requestAnimationFrame(() => {
      root._ocrConnectorWaiting = false;
      drawConnectors(root);
    });
  };

  const setActiveDiff = (id, shouldScroll = false) => {
    document.querySelectorAll('.diff-item').forEach((item) => {
      item.classList.toggle('active', Boolean(id) && item.getAttribute('data-diff-id') === String(id));
    });
    roots().forEach((root) => {
      if (id) {
        root.dataset.activeDiff = String(id);
      } else {
        delete root.dataset.activeDiff;
      }
      root.querySelectorAll('[data-diff-id][data-side]').forEach((mark) => {
        const active = Boolean(id) && mark.getAttribute('data-diff-id') === String(id);
        mark.style.display = active ? (mark.classList.contains('floating-mark') ? 'block' : 'inline-block') : 'none';
      });
      if (id && shouldScroll) {
        const target = root.querySelector(`[data-side="a"][data-diff-id="${id}"]`);
        target?.scrollIntoView({ block: 'center', inline: 'nearest', behavior: 'smooth' });
      }
      schedule(root);
      if (id && shouldScroll) setTimeout(() => schedule(root), 350);
    });
  };

  window.ocrdifSetActiveDiff = setActiveDiff;

  document.addEventListener('scroll', (event) => {
    const source = event.target;
    if (!(source instanceof HTMLElement) || !source.classList.contains('sync-scroll')) return;
    schedule(source.closest('.diff-visual'));
  }, { capture: true, passive: true });

  document.addEventListener('input', (event) => {
    const zoom = event.target;
    if (!(zoom instanceof HTMLInputElement) || !zoom.classList.contains('diff-zoom')) return;
    schedule(zoom.closest('.diff-visual'));
  }, { capture: true });

  document.addEventListener('pointerover', (event) => {
    const item = event.target.closest?.('.diff-item[data-diff-id]');
    if (!item) return;
    setActiveDiff(item.getAttribute('data-diff-id'), true);
  }, { capture: true, passive: true });

  document.addEventListener('pointerout', (event) => {
    const item = event.target.closest?.('.diff-item[data-diff-id]');
    if (!item || item.contains(event.relatedTarget)) return;
    setActiveDiff(null);
  }, { capture: true, passive: true });

  window.addEventListener('resize', () => roots().forEach(schedule), { passive: true });
  setInterval(() => roots().forEach(schedule), 1000);
  setTimeout(() => setActiveDiff(null), 250);
}
"""


def pdf_overlay_marks_html(diffs: list[DiffItem], side: str, linked: bool = False) -> dict[int, str]:
    marks_by_page: dict[int, list[str]] = {}
    for index, diff in enumerate(diffs[:80], start=1):
        if diff.type == "一致":
            continue
        value = diff.source_text if side == "a" else diff.target_text
        box = diff.source_box if side == "a" else diff.target_box
        xs = [point[0] for point in box] if box else [88, 440]
        ys = [point[1] for point in box] if box else [120, 144]
        left = max(3.0, min(xs) / 595 * 100)
        top = max(0.5, (min(ys) - 2) / 842 * 100)
        text_width = (max(1, len(value or "")) * 7 + 8) / 595 * 100
        width = max(1.2, min((max(xs) - min(xs)) / 595 * 100, text_width, 16.0))
        height = max(1.2, (max(ys) - min(ys) - 2) / 842 * 100)
        data = f" data-diff-id='{index}' data-side='{side}'" if linked else ""
        title = esc(f"#{index} {diff.type}: {display_diff_value(value)}")
        marks_by_page.setdefault(diff.page_index, []).append(
            f"<span class='pdf-diff-mark' style='top:{top:.2f}%;left:{left:.2f}%;width:{width:.2f}%;height:{height:.2f}%;'{data} title='{title}'>"
            f"<b>{index}</b>"
            "</span>"
        )
    return {page: "".join(marks) for page, marks in marks_by_page.items()}


def build_demo() -> gr.Blocks:
    with gr.Blocks(title="OCRdif") as demo:
        gr.HTML("<div class='brand'>OCRdif</div>")
        with gr.Row(elem_classes=["workspace"]):
            with gr.Column(scale=2, min_width=280, variant="panel", elem_classes=["left-panel"]):
                file_a = gr.File(label="原件 文件 A", file_count="single", file_types=ALLOWED_SUFFIXES)
                file_b = gr.File(label="比对稿 文件 B", file_count="single", file_types=ALLOWED_SUFFIXES)
                max_pages = gr.Slider(1, 1000, value=1000, step=1, label="最大转换页数")
                with gr.Row():
                    start = gr.Button("开始识别与比对", variant="primary", elem_classes=["primary"])
                    clear = gr.Button("清除")
                package_a = gr.File(label="文件 A 结果 (.zip)", interactive=False)
                package_b = gr.File(label="文件 B 结果 (.zip)", interactive=False)
                gr.Markdown("### 文件 A 解析状态")
                status_a = gr.HTML(status_html(-1))
                message_a = gr.HTML("<p class='message'>等待文件上传。</p>")
                gr.Markdown("### 文件 B 解析状态")
                status_b = gr.HTML(status_html(-1))
                message_b = gr.HTML("<p class='message'>等待文件上传。</p>")

            with gr.Column(scale=7, elem_classes=["main-panel"]):
                with gr.Tabs(elem_classes=["comparison-tabs"]):
                    with gr.Tab("差异对比 (Diff View)"):
                        diff_preview = gr.HTML(diff_compare_html("等待上传文件后生成预览。", "等待上传文件后生成预览。", []))
                    with gr.Tab("文件 A 预览与结果"):
                        gr.Markdown("### 文件 A 预览")
                        file_a_preview = gr.HTML(paper_html("上传文件 A 后显示识别结果。", [], "a"))
                        gr.Markdown("### 文件 A 转换结果")
                        with gr.Tabs():
                            with gr.Tab("Markdown 渲染"):
                                md_a_render = gr.Markdown("")
                            with gr.Tab("Markdown 源码"):
                                md_a_code = gr.Code(language="markdown", elem_classes=["code-scroll"])
                            with gr.Tab("JSON 结构"):
                                json_a_code = gr.Code(language="json", elem_classes=["code-scroll"])
                    with gr.Tab("文件 B 预览与结果"):
                        gr.Markdown("### 文件 B 预览")
                        file_b_preview = gr.HTML(paper_html("上传文件 B 后显示识别结果。", [], "b"))
                        gr.Markdown("### 文件 B 转换结果")
                        with gr.Tabs():
                            with gr.Tab("Markdown 渲染"):
                                md_b_render = gr.Markdown("")
                            with gr.Tab("Markdown 源码"):
                                md_b_code = gr.Code(language="markdown", elem_classes=["code-scroll"])
                            with gr.Tab("JSON 结构"):
                                json_b_code = gr.Code(language="json", elem_classes=["code-scroll"])

            with gr.Column(scale=2, min_width=260, variant="panel", elem_classes=["right-panel"]):
                gr.Markdown("### 比对结果分析")
                diff_list = gr.HTML(diff_list_html(None))
                with gr.Accordion("高级选项", open=True):
                    table_enable = gr.Checkbox(label="启用表格识别", value=True)
                    formula_enable = gr.Checkbox(label="启用公式识别", value=True)
                    image_analysis_enable = gr.Checkbox(label="启用图片分析", value=False)
                    ocr_language = gr.Dropdown(
                        ["ch_lite (Chinese, English, Chinese Traditional, Japan)", "简体中文 + 英文", "繁体中文 + 英文"],
                        value="ch_lite (Chinese, English, Chinese Traditional, Japan)",
                        label="OCR 语言",
                    )
                    ocr_mode = gr.Dropdown(
                        ["自动检测 (Auto)", "强制 OCR (Force OCR)", "强制原生文本 (Force Native Text)"],
                        value="强制 OCR (Force OCR)",
                        label="OCR 模式",
                    )
                    gr.Markdown("**对比忽略项（勾选后，该类内容将被排除在差异对比之外）：**")
                    ignore_items = gr.CheckboxGroup(
                        ["页眉页脚", "图片", "手写与艺术字", "印章/签名"],
                        value=["图片"],
                        label="",
                    )
                    detect_spaces = gr.Checkbox(label="识别字间空格与空行", value=True)
                    ignore_spaces = gr.Checkbox(label="忽略所有空格差异", value=False)
                    ignore_chars = gr.Textbox(label="忽略特殊字符", placeholder="例：·•●")

        start.click(
            run_compare,
            inputs=[
                file_a,
                file_b,
                max_pages,
                ocr_language,
                ocr_mode,
                table_enable,
                formula_enable,
                image_analysis_enable,
                ignore_items,
                detect_spaces,
                ignore_spaces,
                ignore_chars,
            ],
            outputs=[
                status_a,
                status_b,
                message_a,
                message_b,
                diff_preview,
                diff_list,
                package_a,
                package_b,
                file_a_preview,
                md_a_render,
                md_a_code,
                json_a_code,
                file_b_preview,
                md_b_render,
                md_b_code,
                json_b_code,
            ],
        )
        clear.click(
            clear_all,
            outputs=[
                file_a,
                file_b,
                status_a,
                status_b,
                message_a,
                message_b,
                diff_preview,
                diff_list,
                package_a,
                package_b,
                file_a_preview,
                md_a_render,
                md_a_code,
                json_a_code,
                file_b_preview,
                md_b_render,
                md_b_code,
                json_b_code,
            ],
        )
        file_a.change(live_previews, inputs=[file_a, file_b, max_pages], outputs=[diff_preview, file_a_preview, file_b_preview])
        file_b.change(live_previews, inputs=[file_a, file_b, max_pages], outputs=[diff_preview, file_a_preview, file_b_preview])
        max_pages.change(live_previews, inputs=[file_a, file_b, max_pages], outputs=[diff_preview, file_a_preview, file_b_preview])
        demo.load(fn=None, inputs=None, outputs=None, js=LIGHT_JS)
    return demo


def build_demo() -> gr.Blocks:
    with gr.Blocks(title="OCRdif") as demo:
        gr.HTML("<div class='brand'>OCRdif</div>")
        with gr.Row(elem_classes=["workspace"]):
            with gr.Column(scale=2, min_width=280, variant="panel", elem_classes=["left-panel"]):
                with gr.Column(elem_classes=["side-scroll"]):
                    file_a = gr.File(label="原件 文件 A", file_count="single", file_types=ALLOWED_SUFFIXES)
                    file_b = gr.File(label="比对稿 文件 B", file_count="single", file_types=ALLOWED_SUFFIXES)
                    max_pages = gr.Slider(1, 1000, value=1000, step=1, label="最大转换页数")
                    with gr.Row():
                        start = gr.Button("开始识别与比对", variant="primary", elem_classes=["primary"])
                        clear = gr.Button("清除")
                    package_a = gr.File(label="文件 A 结果 (.zip)", interactive=False)
                    package_b = gr.File(label="文件 B 结果 (.zip)", interactive=False)
                    gr.Markdown("### 文件 A 解析状态")
                    status_a = gr.HTML(status_html(-1))
                    message_a = gr.HTML("<p class='message'>等待文件上传。</p>")
                    gr.Markdown("### 文件 B 解析状态")
                    status_b = gr.HTML(status_html(-1))
                    message_b = gr.HTML("<p class='message'>等待文件上传。</p>")

            with gr.Column(scale=7, elem_classes=["main-panel"]):
                with gr.Tabs(elem_classes=["comparison-tabs"]):
                    with gr.Tab("差异对比 (Diff View)"):
                        diff_preview = gr.HTML(diff_compare_html("等待上传文件后生成预览。", "等待上传文件后生成预览。", []))
                    with gr.Tab("文件 A 预览与结果"):
                        gr.Markdown("### 文件 A 预览")
                        file_a_preview = gr.HTML(paper_html("上传文件 A 后显示识别结果。", [], "a"))
                        gr.Markdown("### 文件 A 转换结果")
                        with gr.Tabs():
                            with gr.Tab("Markdown 渲染"):
                                md_a_render = gr.Markdown("")
                            with gr.Tab("Markdown 源码"):
                                md_a_code = gr.Code(language="markdown", elem_classes=["code-scroll"])
                            with gr.Tab("JSON 结构"):
                                json_a_code = gr.Code(language="json", elem_classes=["code-scroll"])
                    with gr.Tab("文件 B 预览与结果"):
                        gr.Markdown("### 文件 B 预览")
                        file_b_preview = gr.HTML(paper_html("上传文件 B 后显示识别结果。", [], "b"))
                        gr.Markdown("### 文件 B 转换结果")
                        with gr.Tabs():
                            with gr.Tab("Markdown 渲染"):
                                md_b_render = gr.Markdown("")
                            with gr.Tab("Markdown 源码"):
                                md_b_code = gr.Code(language="markdown", elem_classes=["code-scroll"])
                            with gr.Tab("JSON 结构"):
                                json_b_code = gr.Code(language="json", elem_classes=["code-scroll"])

            with gr.Column(scale=2, min_width=260, variant="panel", elem_classes=["right-panel"]):
                with gr.Column(elem_classes=["side-scroll"]):
                    gr.Markdown("### 比对结果分析")
                    diff_list = gr.HTML(diff_list_html(None), elem_classes=["result-list"])
                    with gr.Accordion("高级选项", open=True):
                        table_enable = gr.Checkbox(label="启用表格识别", value=True)
                        formula_enable = gr.Checkbox(label="启用公式识别", value=True)
                        image_analysis_enable = gr.Checkbox(label="启用图片分析", value=False)
                        ocr_language = gr.Dropdown(
                            ["ch_lite (Chinese, English, Chinese Traditional, Japan)", "简体中文 + 英文", "繁体中文 + 英文"],
                            value="ch_lite (Chinese, English, Chinese Traditional, Japan)",
                            label="OCR 语言",
                        )
                        ocr_mode = gr.Dropdown(
                            ["自动检测 (Auto)", "强制 OCR (Force OCR)", "强制原生文本 (Force Native Text)"],
                            value="强制 OCR (Force OCR)",
                            label="OCR 模式",
                        )
                        gr.Markdown("**对比忽略项（勾选后，该类内容将被排除在差异对比之外）：**")
                        ignore_items = gr.CheckboxGroup(
                            ["页眉页脚", "图片", "手写与艺术字", "印章/签名"],
                            value=["图片"],
                            label="",
                        )
                        detect_spaces = gr.Checkbox(label="识别字间空格与空行", value=True)
                        ignore_spaces = gr.Checkbox(label="忽略所有空格差异", value=False)
                        ignore_chars = gr.Textbox(label="忽略特殊字符", placeholder="例如：·•—")

        start.click(
            run_compare,
            inputs=[
                file_a,
                file_b,
                max_pages,
                ocr_language,
                ocr_mode,
                table_enable,
                formula_enable,
                image_analysis_enable,
                ignore_items,
                detect_spaces,
                ignore_spaces,
                ignore_chars,
            ],
            outputs=[
                status_a,
                status_b,
                message_a,
                message_b,
                diff_preview,
                diff_list,
                package_a,
                package_b,
                file_a_preview,
                md_a_render,
                md_a_code,
                json_a_code,
                file_b_preview,
                md_b_render,
                md_b_code,
                json_b_code,
            ],
        )
        clear.click(
            clear_all,
            outputs=[
                file_a,
                file_b,
                status_a,
                status_b,
                message_a,
                message_b,
                diff_preview,
                diff_list,
                package_a,
                package_b,
                file_a_preview,
                md_a_render,
                md_a_code,
                json_a_code,
                file_b_preview,
                md_b_render,
                md_b_code,
                json_b_code,
            ],
        )
        file_a.change(live_previews, inputs=[file_a, file_b, max_pages], outputs=[diff_preview, file_a_preview, file_b_preview])
        file_b.change(live_previews, inputs=[file_a, file_b, max_pages], outputs=[diff_preview, file_a_preview, file_b_preview])
        max_pages.change(live_previews, inputs=[file_a, file_b, max_pages], outputs=[diff_preview, file_a_preview, file_b_preview])
        demo.load(fn=None, inputs=None, outputs=None, js=LIGHT_JS)
    return demo


if __name__ == "__main__":
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    WORK_DIR.mkdir(parents=True, exist_ok=True)
    build_demo().launch(
        server_name="127.0.0.1",
        server_port=7860,
        footer_links=[],
        theme=gr.themes.Base(),
        css=CSS,
    )
