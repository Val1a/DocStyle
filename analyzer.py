from __future__ import annotations

from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from formatter import PROFILES


def _cm(value):
    return round(value / 360000, 2) if value is not None else None


def analyze_document(document, profile_name: str):
    """Проверяет базовые параметры DOCX и возвращает понятный список результатов."""
    profile = PROFILES[profile_name]
    results = []

    if document.sections:
        section = document.sections[0]
        margins = [
            ("Левое поле", _cm(section.left_margin), profile["left_cm"]),
            ("Правое поле", _cm(section.right_margin), profile["right_cm"]),
            ("Верхнее поле", _cm(section.top_margin), profile["top_cm"]),
            ("Нижнее поле", _cm(section.bottom_margin), profile["bottom_cm"]),
        ]
        for name, actual, expected in margins:
            ok = actual is not None and abs(actual - expected) <= 0.06
            results.append({
                "status": "Соответствует" if ok else "Нужно исправить",
                "parameter": name,
                "actual": f"{actual:.2f} см" if actual is not None else "Не задано",
                "expected": f"{expected:.2f} см",
            })

    paragraphs = [p for p in document.paragraphs if p.text.strip()]
    if not paragraphs:
        results.append({
            "status": "Нужно исправить", "parameter": "Текст документа",
            "actual": "Текстовые абзацы не найдены", "expected": "Непустые абзацы",
        })
        return results

    # Проверяем первые непустые абзацы, чтобы не перегружать отчёт.
    sample = paragraphs[:30]
    font_sizes, font_names, spacings, indents = [], [], [], []
    for p in sample:
        for run in p.runs:
            if run.text.strip():
                if run.font.size:
                    font_sizes.append(round(run.font.size.pt, 1))
                if run.font.name:
                    font_names.append(run.font.name)
        pf = p.paragraph_format
        if pf.line_spacing is not None and isinstance(pf.line_spacing, (float, int)):
            spacings.append(round(float(pf.line_spacing), 2))
        if pf.first_line_indent is not None:
            indents.append(round(pf.first_line_indent.cm, 2))

    def add(name, actual, expected, ok):
        results.append({
            "status": "Соответствует" if ok else "Нужно исправить",
            "parameter": name,
            "actual": actual,
            "expected": expected,
        })

    expected_font = profile["font"]
    actual_font = sorted(set(font_names))
    add("Шрифт", ", ".join(actual_font) if actual_font else "Не задан явно",
        expected_font, bool(actual_font) and set(actual_font) == {expected_font})

    expected_size = profile["font_size"]
    actual_sizes = sorted(set(font_sizes))
    add("Размер шрифта", ", ".join(map(str, actual_sizes)) + (" пт" if actual_sizes else ""),
        f"{expected_size} пт", bool(actual_sizes) and set(actual_sizes) == {expected_size})

    expected_spacing = profile["line_spacing"]
    actual_spacings = sorted(set(spacings))
    add("Межстрочный интервал",
        ", ".join(map(str, actual_spacings)) if actual_spacings else "Не задан явно",
        str(expected_spacing), bool(actual_spacings) and set(actual_spacings) == {expected_spacing})

    expected_indent = profile["first_line_cm"]
    actual_indents = sorted(set(indents))
    indent_ok = bool(actual_indents) and all(abs(x - expected_indent) <= 0.06 for x in actual_indents)
    add("Абзацный отступ",
        ", ".join(f"{x:.2f} см" for x in actual_indents) if actual_indents else "Не задан явно",
        f"{expected_indent:.2f} см", indent_ok)

    justified = sum(1 for p in sample if p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY)
    add("Выравнивание основного текста",
        f"По ширине: {justified} из {len(sample)} абзацев",
        "Основной текст по ширине", justified >= max(1, int(len(sample) * 0.7)))

    results.append({
        "status": "Информация",
        "parameter": "Область проверки",
        "actual": f"{len(paragraphs)} непустых абзацев; анализ первых {len(sample)}",
        "expected": "Автоматическая оценка базовых параметров",
    })
    results.append({
        "status": "Информация",
        "parameter": "Ограничения",
        "actual": "Смысл, ссылки, нумерация, рисунки и таблицы проверяются отдельно",
        "expected": "Ручная итоговая проверка по требованиям кафедры",
    })
    return results


def format_report(results):
    lines = ["Отчёт проверки документа", "=" * 28]
    for item in results:
        lines.append(f'{item["status"]}: {item["parameter"]} — '
                     f'{item["actual"]}; требуется: {item["expected"]}')
    return "\n".join(lines)
