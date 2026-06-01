from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, List, Optional

import fitz
import numpy as np
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt
from PIL import Image
from rapidocr_onnxruntime import RapidOCR


QUESTION_RE = re.compile(r"^\s*(\d{1,4})\s*[\.:：．、)]\s*(.*)$")
OPTION_RE = re.compile(r"^\s*([A-H])\s*[\.．、)]\s*(.*)$")
OPTION_MARKER_RE = re.compile(r"(?<![A-Za-z0-9])([A-H])\s*[\.．、)]\s*")
PAGE_MARKER_RE = re.compile(r"^【原 PDF 第\s*\d+\s*页】$")
TRUE_FALSE_JOIN_RE = re.compile(r"(?<![A-Za-z0-9])A\s*(正确|对|是)\s*B\s*\.?\s*(错误|错|否)\s*$", re.IGNORECASE)

AD_PATTERNS = [
    r"电网最新最全",
    r"QQ群",
    r"703068729",
    r"衡真",
    r"公众号",
    r"扫码关注",
    r"备考助手",
    r"国网直通",
    r"v\.hzdwpx\.com",
    r"奕诚教育",
    r"hbycedu",
    r"ycedu",
    r"国家电网校园招聘考试",
    r"全国服务电话",
    r"400-?002-?9858",
    r"国网考试资料",
    r"计算机题库$",
    r"冲刺题库",
]

NOISE_RE = re.compile(
    r"^(?:"
    r"第\s*\d+\s*页|"
    r"[.。．]?\d{1,4}|"
    r"使用说明|"
    r"目录|"
    r"第\s*\d+\s*章.*|"
    r"[一二三四五六七八九十]+[\.、．]\s*(单选题|多选题|判断题).*|"
    r"单选题|多选题|判断题|"
    r"计算机网络|操作系统|数据库|数据结构|信息新技术"
    r")$"
)

INSTRUCTION_RE = re.compile(r"(讲解视频|二维码|刷线上版|纸质版题库系统|扫码即可|配备有对应)")


@dataclass
class Item:
    page: int
    kind: str
    text: str


def normalize_text(text: str) -> str:
    replacements = {
        "：": ":",
        "．": ".",
        "（": "(",
        "）": ")",
        "Ａ": "A",
        "Ｂ": "B",
        "Ｃ": "C",
        "Ｄ": "D",
        "Ｅ": "E",
        "Ｆ": "F",
        "Ｇ": "G",
        "Ｈ": "H",
    }
    for src, dst in replacements.items():
        text = text.replace(src, dst)
    text = re.sub(r"[\u00a0\u3000\t\r\n]+", " ", text)
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def format_question(number: str, body: str) -> str:
    return f"{number}：{body.strip()}"


def format_option(letter: str, body: str) -> str:
    return f"{letter.upper()}. {body.strip()}".rstrip()


def split_options(text: str) -> List[str]:
    text = normalize_text(text)
    true_false = TRUE_FALSE_JOIN_RE.match(text)
    if true_false:
        return [format_option("A", true_false.group(1)), format_option("B", true_false.group(2))]
    matches = list(OPTION_MARKER_RE.finditer(text))
    if not matches:
        return [text] if text else []

    prefix = text[: matches[0].start()].strip()
    pieces: List[str] = []
    if prefix:
        pieces.append(prefix)

    for idx, match in enumerate(matches):
        end = matches[idx + 1].start() if idx + 1 < len(matches) else len(text)
        body = text[match.end() : end]
        pieces.append(format_option(match.group(1), body))
    return [piece for piece in pieces if piece.strip()]


def normalize_question_choice_lines(lines: Iterable[str]) -> List[str]:
    normalized: List[str] = []
    for raw in lines:
        text = normalize_text(raw)
        if not text:
            continue
        if PAGE_MARKER_RE.match(text):
            normalized.append(text)
            continue

        question = QUESTION_RE.match(text)
        if question:
            number, body = question.groups()
            true_false = TRUE_FALSE_JOIN_RE.search(body)
            if true_false:
                question_body = body[: true_false.start()].strip()
                normalized.append(format_question(number, question_body))
                normalized.append(format_option("A", true_false.group(1)))
                normalized.append(format_option("B", true_false.group(2)))
                continue

            option_markers = list(OPTION_MARKER_RE.finditer(body))
            if not option_markers:
                normalized.append(format_question(number, body))
                continue

            question_body = body[: option_markers[0].start()].strip()
            normalized.append(format_question(number, question_body))
            normalized.extend(split_options(body[option_markers[0].start() :]))
            continue

        option = OPTION_RE.match(text)
        if option:
            pieces = split_options(text)
            normalized.extend(pieces)
            continue

        if OPTION_MARKER_RE.search(text):
            normalized.extend(split_options(text))
            continue

        normalized.append(text)
    return normalized


def is_ad(text: str) -> bool:
    compact = re.sub(r"\s+", "", text)
    return any(re.search(pattern, compact, re.IGNORECASE) for pattern in AD_PATTERNS)


def is_noise(text: str) -> bool:
    text = normalize_text(text)
    if not text:
        return True
    if is_ad(text):
        return True
    if PAGE_MARKER_RE.match(text):
        return True
    if NOISE_RE.match(text):
        return True
    if INSTRUCTION_RE.search(text):
        return True
    if re.fullmatch(r"[.。．,，、\-—_ ]+", text):
        return True
    return False


def is_probable_continuation(text: str) -> bool:
    text = normalize_text(text)
    if is_noise(text) or QUESTION_RE.match(text) or OPTION_RE.match(text):
        return False
    if len(text) <= 1:
        return False
    return bool(re.search(r"[\u4e00-\u9fffA-Za-z0-9]", text))


def find_pdf(pdf_path: Path) -> Path:
    if pdf_path.exists():
        return pdf_path
    raise FileNotFoundError(str(pdf_path))


def render_page(page: fitz.Page, scale: float = 2.2) -> np.ndarray:
    pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
    return np.array(img)


def ocr_lines(ocr: RapidOCR, page: fitz.Page) -> List[str]:
    arr = render_page(page)
    result, _ = ocr(arr)
    lines = []
    for item in result or []:
        _, text, _ = item
        text = normalize_text(str(text))
        if not text or is_ad(text):
            continue
        lines.append(text)
    return lines


def build_question_items(lines: List[str]) -> List[Item]:
    items: List[Item] = []
    current_page = 0
    for line in normalize_question_choice_lines(lines):
        if PAGE_MARKER_RE.match(line):
            match = re.search(r"(\d+)", line)
            if match:
                current_page = int(match.group(1))
            continue
        if is_noise(line):
            continue
        if QUESTION_RE.match(line):
            items.append(Item(current_page, "question", line))
            continue
        if OPTION_RE.match(line):
            if items:
                items.append(Item(current_page, "option", line))
            continue
        if items and items[-1].kind in {"question", "option"} and is_probable_continuation(line):
            items[-1].text = f"{items[-1].text}{line}"
    return items


def add_doc_styles(doc: Document) -> None:
    styles = doc.styles
    styles["Normal"].font.name = "宋体"
    styles["Normal"]._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    styles["Normal"].font.size = Pt(10.5)
    for style_name in ["Heading 1", "Heading 2"]:
        styles[style_name].font.name = "宋体"
        styles[style_name]._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")


def write_docx(items: List[Item], output_path: Path) -> None:
    doc = Document()
    add_doc_styles(doc)

    for item in items:
        paragraph = doc.add_paragraph()
        paragraph.paragraph_format.space_after = Pt(4)
        paragraph.paragraph_format.line_spacing = 1.15
        run = paragraph.add_run(item.text)
        if item.kind in {"marker", "question"}:
            run.bold = True

    doc.save(output_path)


def convert_pdf_to_docx(pdf_path: str | Path, output_dir: str | Path, pages: Optional[List[int]] = None) -> Path:
    pdf_path = find_pdf(Path(pdf_path))
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / f"{pdf_path.stem}.docx"
    ocr = RapidOCR()
    doc = fitz.open(str(pdf_path))
    selected_pages = pages or list(range(1, doc.page_count + 1))
    raw_lines: List[str] = []
    for page_num in selected_pages:
        page = doc[page_num - 1]
        raw_lines.append(f"【原 PDF 第 {page_num} 页】")
        raw_lines.extend(ocr_lines(ocr, page))
    items = build_question_items(raw_lines)
    write_docx(items, output_path)
    return output_path
