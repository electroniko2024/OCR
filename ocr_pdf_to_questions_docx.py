import argparse
import os
import re
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import List, Optional, Sequence, Tuple

import fitz
import numpy as np
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt
from PIL import Image
from rapidocr_onnxruntime import RapidOCR


DEFAULT_PDF_NAME = "信息新技术+计算机网络+数据库 212.pdf"
DEFAULT_OUTPUT_NAME = "信息新技术_计算机网络_数据库_题目版.docx"
DEFAULT_LOG_NAME = "ocr_review_log.txt"

AD_PATTERNS = [
    r"电网最新最全备考资料",
    r"电网最新最全",
    r"Q+\s*群?\s*7\s*0\s*3\s*0\s*6\s*8\s*7\s*2\s*9",
    r"QQ群\s*\d+",
    r"3Q\s*6872",
    r"衡真教育",
    r"全国统一服务热线",
    r"400\s*678\s*1236",
    r"微信公众号",
    r"衡真",
    r"网校地址",
    r"v\.hzdwpx\.com",
    r"公众号.*",
    r"扫码关注",
    r"获取更多.*资料",
    r"国网直通",
    r"备考助手",
]

AD_FRAGMENT_PATTERNS = [
    r"(?:Q+\s*群?)?\s*7\s*0\s*3\s*0\s*6\s*8\s*7\s*2\s*9.*$",
    r"(?:Q+\s*群?)?\s*703068729.*$",
    r"群\s*703068(?:729)?.*$",
    r"703068(?:729)?.*$",
    r"电网最新最全.*$",
    r"703\s*(?=(?:判断题|单选题|多选题|$))",
]

SECTION_PATTERNS = [
    r"^第\s*\d+\s*[章节]",
    r"^[一二三四五六七八九十]+[、.．]\s*(单选题|多选题|判断题|填空题|简答题|综合题)",
]

ANSWER_STOP_PATTERNS = [
    r"^答案[:：]",
    r"^参考答案",
    r"^解析[:：]",
    r"^答案解析",
    r"^正确答案",
]

QUESTION_RE = re.compile(r"^\s*(?:\d{1,4}|[一二三四五六七八九十]{1,4})\s*[\.:：．、)]")
QUESTION_BODY_RE = re.compile(r"^\s*((?:\d{1,4}|[一二三四五六七八九十]{1,4}))\s*[\.:：．、)]\s*(.*)$")
OPTION_RE = re.compile(r"^\s*[A-H]\s*[\.:：．、)]")
INLINE_OPTION_RE = re.compile(r"(?<![A-Za-z])([A-D])\s*[\.:：．、)]\s*")
BARE_OPTION_RE = re.compile(r"^\s*([A-H])\s*[\.:：．、)]\s*$")


@dataclass
class OcrLine:
    text: str
    confidence: float
    bbox: Sequence[Sequence[float]]
    page: int


def find_default_pdf() -> Optional[Path]:
    direct = Path.home() / "Desktop" / "题库" / DEFAULT_PDF_NAME
    if direct.exists():
        return direct
    root = Path.home() / "Desktop" / "题库"
    if root.exists():
        for candidate in root.glob("*.pdf"):
            if candidate.name == DEFAULT_PDF_NAME:
                return candidate
    return None


def parse_pages(spec: str, total_pages: int) -> List[int]:
    pages = set()
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            start_s, end_s = part.split("-", 1)
            start = int(start_s)
            end = int(end_s)
            pages.update(range(start, end + 1))
        else:
            pages.add(int(part))
    return [p for p in sorted(pages) if 1 <= p <= total_pages]


def normalize_text(text: str) -> str:
    text = text.strip()
    text = text.replace("．", ".")
    text = text.replace("：", ":")
    text = text.replace("（", "(").replace("）", ")")
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def is_ad_line(text: str) -> bool:
    compact = re.sub(r"\s+", "", text)
    for pattern in AD_PATTERNS:
        if re.search(pattern, compact, re.IGNORECASE):
            return True
    return False


def clean_ad_fragments(text: str) -> str:
    cleaned = text
    for pattern in AD_FRAGMENT_PATTERNS:
        cleaned = re.sub(pattern, "", cleaned, flags=re.IGNORECASE)
    return normalize_text(cleaned)


def is_section_line(text: str) -> bool:
    return any(re.search(pattern, text) for pattern in SECTION_PATTERNS)


def is_answer_or_analysis(text: str) -> bool:
    return any(re.search(pattern, text) for pattern in ANSWER_STOP_PATTERNS)


def line_center_y(line: OcrLine) -> float:
    return sum(point[1] for point in line.bbox) / len(line.bbox)


def line_center_x(line: OcrLine) -> float:
    return sum(point[0] for point in line.bbox) / len(line.bbox)


def line_height(line: OcrLine) -> float:
    ys = [point[1] for point in line.bbox]
    return max(ys) - min(ys)


def render_page(page: fitz.Page, scale: float) -> np.ndarray:
    pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
    image = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
    return np.array(image)


def ocr_page(ocr: RapidOCR, page: fitz.Page, page_number: int, scale: float) -> List[OcrLine]:
    image = render_page(page, scale)
    result, _ = ocr(image)
    lines = []
    for item in result or []:
        bbox, text, confidence = item
        text = normalize_text(str(text))
        if not text:
            continue
        lines.append(OcrLine(text=text, confidence=float(confidence), bbox=bbox, page=page_number))
    return sort_lines_reading_order(lines)


def sort_lines_reading_order(lines: Sequence[OcrLine]) -> List[OcrLine]:
    if not lines:
        return []

    sorted_by_y = sorted(lines, key=line_center_y)
    heights = [max(12.0, line_height(line)) for line in sorted_by_y]
    row_tolerance = max(10.0, float(np.median(heights)) * 0.65)

    rows: List[List[OcrLine]] = []
    current_row: List[OcrLine] = []
    current_y: Optional[float] = None

    for line in sorted_by_y:
        y = line_center_y(line)
        if current_y is None or abs(y - current_y) <= row_tolerance:
            current_row.append(line)
            current_y = y if current_y is None else (current_y * (len(current_row) - 1) + y) / len(current_row)
        else:
            rows.append(sorted(current_row, key=line_center_x))
            current_row = [line]
            current_y = y

    if current_row:
        rows.append(sorted(current_row, key=line_center_x))

    ordered: List[OcrLine] = []
    for row in rows:
        ordered.extend(row)
    return ordered


def looks_like_keepable_line(text: str) -> bool:
    if not text:
        return False
    if is_ad_line(text) or is_answer_or_analysis(text):
        return False
    if is_section_line(text) or QUESTION_RE.search(text) or OPTION_RE.search(text):
        return True
    if len(text) <= 2 and not re.search(r"[A-H]|[对错是否]", text):
        return False
    return bool(re.search(r"[\u4e00-\u9fffA-Za-z0-9]", text))


def merge_broken_lines(lines: Sequence[str]) -> List[str]:
    merged: List[str] = []
    for raw in lines:
        text = normalize_text(raw)
        if not text:
            continue
        if not merged:
            merged.append(text)
            continue

        starts_new = bool(QUESTION_RE.search(text) or OPTION_RE.search(text) or is_section_line(text))
        previous = merged[-1]
        previous_is_bare_option = bool(BARE_OPTION_RE.search(previous))
        previous_is_option = bool(OPTION_RE.search(previous))
        previous_incomplete = previous.endswith(("(", "（", "为", "是", "的", "和", "或", "与", "从", "选择", "路"))

        if starts_new:
            merged.append(text)
        elif previous_is_bare_option:
            merged[-1] = previous + text
        elif previous_is_option and len(text) <= 24:
            # OCR often drops C/D labels in multi-column option rows. Keep the
            # short fragment separate so patch_missing_option_labels can restore
            # the likely option label instead of gluing it to B.
            merged.append(text)
        elif len(text) <= 12 and re.search(r"[\u4e00-\u9fffA-Za-z0-9]", previous) and len(previous) <= 24:
            merged.append(text)
        elif previous_incomplete or len(text) <= 18:
            merged[-1] = previous + text
        else:
            merged.append(text)
    return merged


def patch_missing_option_labels(lines: Sequence[str], review: List[str], page_number: int) -> List[str]:
    patched: List[str] = []
    current_question: Optional[str] = None
    question_option_letters: List[str] = []

    for text in lines:
        if QUESTION_RE.search(text):
            current_question = text
            question_option_letters = []
            patched.append(text)
            continue
        if OPTION_RE.search(text):
            letter = re.sub(r"[\s\.．、)]", "", text)[0].upper()
            question_option_letters.append(letter)
            patched.append(text)
            continue

        if current_question and re.search(r"[\u4e00-\u9fffA-Za-z0-9]", text) and len(text) <= 24:
            expected = "ABCD"
            if len(question_option_letters) < len(expected):
                candidate = expected[len(question_option_letters)]
                patched_text = f"{candidate}.{text}"
                question_option_letters.append(candidate)
                patched.append(patched_text)
                review.append(f"第{page_number}页 自动补选项标签 {candidate}: {text}")
                continue

        patched.append(text)

    return patched


def maybe_split_question_and_option(question_text: str, next_option_letters: Sequence[str]) -> Tuple[str, Optional[str]]:
    if "A" in next_option_letters or "B" not in next_option_letters:
        return question_text, None

    split_match = re.search(r"([。？?：:]\s*)([\u4e00-\u9fffA-Za-z0-9].{1,24})$", question_text)
    if not split_match:
        return question_text, None

    trailing = normalize_text(split_match.group(2))
    if not trailing or QUESTION_RE.search(trailing) or OPTION_RE.search(trailing):
        return question_text, None

    stem = normalize_text(question_text[: split_match.start(2)])
    stem_without_number = QUESTION_RE.sub("", stem).strip()
    if len(trailing) < 2 or len(stem_without_number) < 8:
        return question_text, None
    return stem, f"A.{trailing}"


def repair_question_option_blocks(lines: Sequence[str], review: List[str], page_number: int) -> List[str]:
    repaired: List[str] = []
    i = 0
    while i < len(lines):
        text = lines[i]
        if not QUESTION_RE.search(text):
            repaired.append(text)
            i += 1
            continue

        block_start = i + 1
        block_end = block_start
        next_letters: List[str] = []
        while block_end < len(lines) and not QUESTION_RE.search(lines[block_end]) and not is_section_line(lines[block_end]):
            if OPTION_RE.search(lines[block_end]):
                letter = re.sub(r"[\s\.．、)]", "", lines[block_end])[0].upper()
                next_letters.append(letter)
            block_end += 1

        stem, synthetic_option = maybe_split_question_and_option(text, next_letters)
        repaired.append(stem)
        if synthetic_option:
            repaired.append(synthetic_option)
            review.append(f"第{page_number}页 从题干拆出 A 选项: {synthetic_option}")
        repaired.extend(lines[block_start:block_end])
        i = block_end

    return repaired


def split_inline_options(text: str) -> List[str]:
    matches = list(INLINE_OPTION_RE.finditer(text))
    if not matches:
        return [text]

    parts: List[str] = []
    head = normalize_text(text[: matches[0].start()])
    if head:
        parts.append(head)

    for index, match in enumerate(matches):
        end = matches[index + 1].start() if index + 1 < len(matches) else len(text)
        body = normalize_text(text[match.end() : end])
        parts.append(f"{match.group(1)}. {body}".rstrip())

    return parts


def normalize_question_option_lines(lines: Sequence[str]) -> List[str]:
    normalized: List[str] = []
    for raw in lines:
        text = normalize_text(raw)
        if not text:
            continue

        pieces = split_inline_options(text)
        for piece in pieces:
            question_match = QUESTION_BODY_RE.match(piece)
            if question_match:
                number, body = question_match.groups()
                normalized.append(f"{number}：{body.strip()}")
                continue

            option_match = OPTION_RE.match(piece)
            if option_match:
                option_parts = split_inline_options(piece)
                if option_parts == [piece]:
                    letter = re.sub(r"[\s\.．、)]", "", piece)[0].upper()
                    body = re.sub(r"^\s*[A-H]\s*[\.．、)]\s*", "", piece).strip()
                    normalized.append(f"{letter}. {body}")
                else:
                    normalized.extend(option_parts)
                continue

            normalized.append(piece)

    return normalized


def extract_question_lines(ocr_lines: Sequence[OcrLine]) -> Tuple[List[str], List[str], int]:
    kept: List[str] = []
    review: List[str] = []
    removed_ads = 0
    removed_details: List[str] = []
    skipping_answer = False

    for line in ocr_lines:
        text = normalize_text(line.text)
        if is_ad_line(text):
            removed_ads += 1
            removed_details.append(f"第{line.page}页 整行广告过滤: {text}")
            continue
        cleaned_text = clean_ad_fragments(text)
        if cleaned_text != text:
            removed_ads += 1
            removed_details.append(f"第{line.page}页 行内广告清理: {text} -> {cleaned_text}")
            text = cleaned_text
        if not text:
            continue
        if is_answer_or_analysis(text):
            skipping_answer = True
            continue
        if QUESTION_RE.search(text) or is_section_line(text):
            skipping_answer = False
        if skipping_answer:
            continue
        if looks_like_keepable_line(text):
            kept.append(text)
            if line.confidence < 0.85:
                review.append(f"第{line.page}页 低置信度 {line.confidence:.2f}: {text}")

    merged = merge_broken_lines(kept)
    page_number = ocr_lines[0].page if ocr_lines else 0
    patched = patch_missing_option_labels(merged, review, page_number)
    repaired = repair_question_option_blocks(patched, review, page_number)
    review[:0] = removed_details
    normalized = normalize_question_option_lines(repaired)
    return normalized, review, removed_ads


def contains_ad_text(text: str) -> bool:
    return is_ad_line(text)


def add_doc_styles(doc: Document) -> None:
    styles = doc.styles
    styles["Normal"].font.name = "宋体"
    styles["Normal"]._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    styles["Normal"].font.size = Pt(10.5)
    for style_name in ["Heading 1", "Heading 2"]:
        styles[style_name].font.name = "宋体"
        styles[style_name]._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")


def add_line(doc: Document, text: str) -> None:
    if is_section_line(text):
        level = 1 if text.startswith("第") else 2
        doc.add_heading(text, level=level)
        return
    para = doc.add_paragraph()
    para.paragraph_format.space_after = Pt(4)
    para.paragraph_format.line_spacing = 1.15
    run = para.add_run(text)
    if QUESTION_RE.search(text):
        run.bold = True


def write_docx(pages: Sequence[Tuple[int, List[str]]], review_lines: Sequence[str], output_path: Path) -> None:
    doc = Document()
    add_doc_styles(doc)
    title = doc.add_heading("信息新技术、计算机网络、数据库题目整理", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    note = doc.add_paragraph("说明：本文档由扫描 PDF 自动 OCR 生成，已过滤广告水印信息；仅保留题干和选项。")
    note.alignment = WD_ALIGN_PARAGRAPH.CENTER

    for page_number, lines in pages:
        if not lines:
            continue
        marker = doc.add_paragraph(f"【原 PDF 第 {page_number} 页】")
        marker.runs[0].bold = True
        for line in lines:
            add_line(doc, line)

    doc.save(output_path)


def process(pdf_path: Path, output_path: Path, log_path: Path, pages: Optional[List[int]], scale: float) -> None:
    doc = fitz.open(str(pdf_path))
    selected_pages = pages or list(range(1, doc.page_count + 1))
    ocr = RapidOCR()
    all_pages: List[Tuple[int, List[str]]] = []
    review_lines: List[str] = []
    log_entries: List[str] = [
        f"PDF: {pdf_path}",
        f"pages_total: {doc.page_count}",
        f"pages_selected: {','.join(str(p) for p in selected_pages)}",
        f"scale: {scale}",
        "",
    ]

    for page_number in selected_pages:
        page = doc[page_number - 1]
        ocr_lines = ocr_page(ocr, page, page_number, scale)
        kept, review, removed_ads = extract_question_lines(ocr_lines)
        residual_ads = [line for line in kept if contains_ad_text(line)]
        all_pages.append((page_number, kept))
        review_lines.extend(review)
        if residual_ads:
            review_lines.extend(f"第{page_number}页 疑似广告残留: {line}" for line in residual_ads)
        log_entries.append(
            f"page={page_number} ocr_lines={len(ocr_lines)} kept_lines={len(kept)} "
            f"removed_ad_lines={removed_ads} review_items={len(review)}"
        )
        print(log_entries[-1], flush=True)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    write_docx(all_pages, review_lines, output_path)
    log_path.write_text("\n".join(log_entries + ["", "review:"] + list(review_lines)), encoding="utf-8")


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="OCR a scanned question-bank PDF into a cleaned DOCX.")
    parser.add_argument("--pdf", type=Path, default=None, help="Source PDF path.")
    parser.add_argument("--output", type=Path, default=Path(DEFAULT_OUTPUT_NAME), help="Output DOCX path.")
    parser.add_argument("--log", type=Path, default=Path(DEFAULT_LOG_NAME), help="OCR review log path.")
    parser.add_argument("--pages", type=str, default=None, help="1-based pages, e.g. 1,4,10-12. Defaults to all pages.")
    parser.add_argument("--scale", type=float, default=2.5, help="PDF render scale for OCR.")
    args = parser.parse_args(argv)

    pdf_path = args.pdf or find_default_pdf()
    if not pdf_path or not pdf_path.exists():
        print("ERROR: source PDF not found. Pass --pdf explicitly.", file=sys.stderr)
        return 2

    with fitz.open(str(pdf_path)) as probe:
        pages = parse_pages(args.pages, probe.page_count) if args.pages else None
        if args.pages and not pages:
            print("ERROR: --pages parsed to an empty page set.", file=sys.stderr)
            return 2

    process(pdf_path, args.output, args.log, pages, args.scale)
    print(f"DOCX written: {args.output}")
    print(f"Log written: {args.log}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
