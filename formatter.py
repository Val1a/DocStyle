from __future__ import annotations

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.shared import Cm, Pt
from docx.text.paragraph import Paragraph
from docx.table import Table
from docx.oxml.text.paragraph import CT_P
from docx.oxml.table import CT_Tbl


PROFILES = {
    "Методические указания МИРЭА": {
        "font": "Times New Roman",
        "font_size": 14,
        "line_spacing": 1.5,
        "first_line_cm": 1.25,
        "left_cm": 3.0,
        "right_cm": 1.0,
        "top_cm": 2.0,
        "bottom_cm": 2.0,
        "alignment": "justify",
    },
    "ГОСТ 7.32-2017 (базовый профиль)": {
        "font": "Times New Roman",
        "font_size": 14,
        "line_spacing": 1.5,
        "first_line_cm": 1.25,
        "left_cm": 3.0,
        "right_cm": 1.5,
        "top_cm": 2.0,
        "bottom_cm": 2.0,
        "alignment": "justify",
    },
}


def _iter_block_items(parent):
    """Итерирует абзацы и таблицы в порядке расположения в документе."""
    if hasattr(parent, "element") and hasattr(parent.element, "body"):
        parent_elm = parent.element.body
    elif hasattr(parent, "_tc"):
        parent_elm = parent._tc
    else:
        parent_elm = parent._element
    for child in parent_elm.iterchildren():
        if isinstance(child, CT_P):
            yield Paragraph(child, parent)
        elif isinstance(child, CT_Tbl):
            yield Table(child, parent)


def _set_run_font(run, font_name, font_size, bold=None):
    run.font.name = font_name
    run.font.size = Pt(font_size)
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        from docx.oxml import OxmlElement
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for key in ("ascii", "hAnsi", "cs", "eastAsia"):
        rfonts.set(f"{{http://schemas.openxmlformats.org/wordprocessingml/2006/main}}{key}", font_name)
    if bold is not None:
        run.bold = bold


def _looks_like_heading(text: str) -> int:
    stripped = text.strip()
    if not stripped:
        return 0
    if len(stripped) > 150:
        return 0
    if stripped.lower() in {"введение", "заключение", "список использованных источников",
                            "список литературы", "приложения"}:
        return 1
    import re
    if re.match(r"^(ГЛАВА\s+\d+|Глава\s+\d+)\b", stripped, re.IGNORECASE):
        return 1
    if re.match(r"^\d+\.\d+\.\s+", stripped):
        return 2
    if re.match(r"^\d+\.\s+", stripped):
        return 1
    return 0


def _format_paragraph(paragraph, profile):
    text = paragraph.text.strip()
    heading_level = _looks_like_heading(text)
    paragraph.paragraph_format.line_spacing = profile["line_spacing"]
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.widow_control = True

    if heading_level:
        paragraph.paragraph_format.first_line_indent = Cm(0)
        paragraph.paragraph_format.keep_with_next = True
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER if heading_level == 1 else WD_ALIGN_PARAGRAPH.LEFT
        for run in paragraph.runs:
            _set_run_font(run, profile["font"], profile["font_size"], bold=True)
    else:
        paragraph.paragraph_format.first_line_indent = Cm(profile["first_line_cm"])
        paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        for run in paragraph.runs:
            _set_run_font(run, profile["font"], profile["font_size"])


def format_document(document, profile_name: str):
    """Применяет базовые параметры выбранного профиля к DOCX."""
    if profile_name not in PROFILES:
        raise ValueError(f"Неизвестный профиль: {profile_name}")
    profile = PROFILES[profile_name]

    for section in document.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.left_margin = Cm(profile["left_cm"])
        section.right_margin = Cm(profile["right_cm"])
        section.top_margin = Cm(profile["top_cm"])
        section.bottom_margin = Cm(profile["bottom_cm"])

    # Обычные абзацы документа
    for paragraph in document.paragraphs:
        _format_paragraph(paragraph, profile)

    # Таблицы: шрифт и размер в ячейках; абзацы таблиц без красной строки.
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    paragraph.paragraph_format.first_line_indent = Cm(0)
                    paragraph.paragraph_format.line_spacing = profile["line_spacing"]
                    paragraph.paragraph_format.space_before = Pt(0)
                    paragraph.paragraph_format.space_after = Pt(0)
                    for run in paragraph.runs:
                        _set_run_font(run, profile["font"], profile["font_size"])

    # Колонтитулы
    for section in document.sections:
        for part in (section.header, section.footer):
            for paragraph in part.paragraphs:
                for run in paragraph.runs:
                    _set_run_font(run, profile["font"], profile["font_size"])

    return document
