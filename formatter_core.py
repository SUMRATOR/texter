"""Shared PDF recognition and DOCX formatting logic for the desktop application."""
from __future__ import annotations

import io
import re

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt
from docx.oxml.ns import qn
from pypdf import PdfReader

DEFAULTS = {
    "font": "Times New Roman", "font_size": 14, "line_spacing": 1.5,
    "first_line": 1.25, "margin_top": 2, "margin_bottom": 2,
    "margin_left": 3, "margin_right": 1.5, "alignment": "justify",
}


def extract_pdf_text(pdf_data: bytes) -> str:
    """Extract text from a PDF with a selectable text layer (not OCR)."""
    reader = PdfReader(io.BytesIO(pdf_data))
    return "\n".join(page.extract_text() or "" for page in reader.pages).strip()


def detect_settings(text: str) -> tuple[dict, list[str]]:
    """Heuristically extract common typography values from requirement text."""
    settings = DEFAULTS.copy()
    found = []
    source = re.sub(r"\s+", " ", text.lower().replace("ё", "е"))

    for pattern, font in [
        (r"times\s+new\s+roman|таймс\s+нью\s+роман", "Times New Roman"),
        (r"arial|ариал", "Arial"), (r"calibri|калибри", "Calibri"),
        (r"georgia|георгия", "Georgia"),
    ]:
        if re.search(pattern, source):
            settings["font"] = font
            found.append(f"Шрифт: {font}")
            break

    size_match = re.search(
        r"(?:размер(?:ом)?\s+шрифта|кегль|шрифт(?:ом)?)[^\d]{0,25}(\d{1,2})",
        source,
    ) or re.search(r"(\d{1,2})\s*(?:пт|pt|пункт(?:а|ов)?)", source)
    if size_match and 8 <= int(size_match.group(1)) <= 24:
        settings["font_size"] = int(size_match.group(1))
        found.append(f"Размер шрифта: {settings['font_size']} пт")

    for key, pattern, label, low, high in [
        ("line_spacing", r"(?:межстрочн(?:ый|ого)\s+интервал|интервал\s+между\s+строками)[^\d]{0,30}(\d(?:[,.]\d+)?)", "Межстрочный интервал", 1, 3),
        ("first_line", r"(?:первая\s+строка|красная\s+строка|абзацн(?:ый|ого)\s+отступ)[^\d]{0,35}(\d(?:[,.]\d+)?)\s*(?:см|сантиметр)?", "Отступ первой строки", 0, 3),
        ("margin_left", r"лев(?:ое|ого)\s+поле[^\d]{0,25}(\d(?:[,.]\d+)?)", "Левое поле", .5, 6),
        ("margin_right", r"прав(?:ое|ого)\s+поле[^\d]{0,25}(\d(?:[,.]\d+)?)", "Правое поле", .5, 6),
        ("margin_top", r"верхн(?:ее|его)\s+поле[^\d]{0,25}(\d(?:[,.]\d+)?)", "Верхнее поле", .5, 6),
        ("margin_bottom", r"нижн(?:ее|его)\s+поле[^\d]{0,25}(\d(?:[,.]\d+)?)", "Нижнее поле", .5, 6),
    ]:
        match = re.search(pattern, source)
        if match:
            value = float(match.group(1).replace(",", "."))
            if low <= value <= high:
                settings[key] = value
                found.append(f"{label}: {value:g}" + (" см" if key != "line_spacing" else ""))

    if re.search(r"по ширине|выравнивание\s+по\s+ширине", source):
        settings["alignment"] = "justify"
        found.append("Выравнивание по ширине")
    elif re.search(r"по левому краю|выравнивание\s+по\s+лев", source):
        settings["alignment"] = "left"
        found.append("Выравнивание по левому краю")
    elif re.search(r"по центру|выравнивание\s+по\s+центру", source):
        settings["alignment"] = "center"
        found.append("Выравнивание по центру")

    return settings, found


def _number(values: dict, name: str, default: float, minimum: float, maximum: float) -> float:
    try:
        value = float(values.get(name, default))
    except (TypeError, ValueError):
        value = float(default)
    return min(max(value, minimum), maximum)


def make_docx(text: str, settings: dict) -> io.BytesIO:
    """Create a Word document without an artificial text-size limit."""
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Cm(_number(settings, "margin_top", 2, .5, 6))
    section.bottom_margin = Cm(_number(settings, "margin_bottom", 2, .5, 6))
    section.left_margin = Cm(_number(settings, "margin_left", 3, .5, 6))
    section.right_margin = Cm(_number(settings, "margin_right", 1.5, .5, 6))

    font = settings.get("font", "Times New Roman")
    if font not in {"Times New Roman", "Arial", "Calibri", "Georgia"}:
        font = "Times New Roman"
    size = _number(settings, "font_size", 14, 8, 24)
    spacing = _number(settings, "line_spacing", 1.5, 1, 3)
    indent = _number(settings, "first_line", 1.25, 0, 3)
    alignment = {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER}.get(
        settings.get("alignment"), WD_ALIGN_PARAGRAPH.JUSTIFY
    )

    normal = doc.styles["Normal"]
    normal.font.name = font
    normal.font.size = Pt(size)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), font)
    normal.paragraph_format.line_spacing = spacing
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)

    # Read lines incrementally so the UI doesn't need to impose a text-length cap.
    # AI-generated text often separates paragraphs with empty or whitespace-only lines;
    # in a formatted Word document paragraph indents already provide separation.
    for raw in io.StringIO(text):
        line = raw.rstrip("\r\n")
        if not line.strip():
            continue
        paragraph = doc.add_paragraph()
        paragraph.alignment = alignment
        paragraph.paragraph_format.first_line_indent = Cm(indent)
        paragraph.paragraph_format.line_spacing = spacing
        run = paragraph.add_run(line)
        run.font.name = font
        run.font.size = Pt(size)
        run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), font)

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output
