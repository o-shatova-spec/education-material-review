"""Підрахунок фактичного обсягу файлів і буквальна перевірка вимог ТЗ.

Не виконує ШІ-експертизу, не перевіряє QR/URL/карти та не змінює ТЗ.
Розбіжності у формулюваннях ТЗ збережені окремими перевірками.

Джерело вимог: надане користувачем ТЗ, Додаток 1, пп. 3.2, 4.3, 8.1, 9.2.
"""
from __future__ import annotations

from io import BytesIO
from pathlib import Path
from typing import Any
from zipfile import ZipFile, BadZipFile
from xml.etree import ElementTree as ET

import pymupdf


# Вимоги наведено без редакційного «узгодження» між різними пунктами ТЗ.
WORKSHEET_RULES = (
    ("Додаток 1, п. 3.2", "мінімально 1–2 сторінки на урок", 1, 2),
    ("Додаток 1, п. 9.2", "мінімально 3–4 сторінки", 3, 4),
)
PRESENTATION_RULES = (
    ("Додаток 1, п. 3.2", "мінімально 10–15 слайдів на урок", 10, 15),
    ("Додаток 1, п. 4.3", "мінімально 10–15 слайдів", 10, 15),
    ("Додаток 1, п. 9.2", "мінімально 10–15 слайдів", 10, 15),
)


def _count_pptx_slides(data: bytes) -> int:
    """Кількість слайдів за presentation.xml та його relationship ID.

    На відміну від простого підрахунку slide*.xml, не рахуємо сторонні
    або непід'єднані XML, що випадково залишилися в архіві.
    """
    pns = "http://schemas.openxmlformats.org/presentationml/2006/main"
    rns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    relns = "http://schemas.openxmlformats.org/package/2006/relationships"
    try:
        with ZipFile(BytesIO(data)) as zf:
            root = ET.fromstring(zf.read("ppt/presentation.xml"))
            relroot = ET.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
            slide_rel_ids = {
                rel.attrib["Id"]
                for rel in relroot.findall(f"{{{relns}}}Relationship")
                if rel.attrib.get("Type", "").endswith("/slide")
            }
            slide_ids = root.findall(f".//{{{pns}}}sldIdLst/{{{pns}}}sldId")
            if any(s.attrib.get(f"{{{rns}}}id") not in slide_rel_ids for s in slide_ids):
                raise ValueError("У PPTX є слайди з пошкодженими зв'язками.")
            return len(slide_ids)
    except (BadZipFile, KeyError, ET.ParseError) as exc:
        raise ValueError("Не вдалося визначити кількість слайдів: пошкоджений або некоректний PPTX.") from exc


def count_extent(filename: str, data: bytes, *, pdf_page_count: int | None = None) -> dict[str, Any]:
    """Повернути перевірений обсяг файлу або явно позначити невизначеність.

    pdf_page_count: кількість сторінок відповідної, звіреної з DOCX PDF-версії.
    Без такого підтвердження не припускаємо сторінки DOCX за абзацами.
    """
    ext = Path(filename).suffix.lower()
    if not isinstance(data, bytes):
        raise TypeError("data має містити байти файлу")
    if ext == ".pdf":
        with pymupdf.open(stream=data, filetype="pdf") as document:
            return {"format": "PDF", "unit": "сторінки", "count": len(document),
                    "method": "кількість сторінок у PDF", "verified": True}
    if ext == ".pptx":
        return {"format": "PPTX", "unit": "слайди", "count": _count_pptx_slides(data),
                "method": "структура презентації PPTX", "verified": True}
    if ext == ".docx":
        if pdf_page_count is not None:
            if isinstance(pdf_page_count, bool) or not isinstance(pdf_page_count, int) or pdf_page_count < 1:
                raise ValueError("pdf_page_count має бути додатним цілим числом")
            return {"format": "DOCX", "unit": "сторінки", "count": pdf_page_count,
                    "method": "відповідна перевірена PDF-версія", "verified": True}
        return {"format": "DOCX", "unit": "сторінки", "count": None,
                "method": "для точного підрахунку потрібна відповідна PDF-версія", "verified": False}
    raise ValueError(f"Формат {ext or '(без розширення)'} не підтримано для підрахунку обсягу")


def _evaluate_rule(count: int | None, clause: str, requirement: str,
                   lower: int, upper: int) -> dict[str, Any]:
    """Не замінюємо інтервал ТЗ довільно вибраним єдиним мінімумом."""
    if count is None:
        status = "не перевірено"
        explanation = "Фактичний обсяг не визначено."
    elif count < lower:
        status = "грубе порушення"
        explanation = f"Фактичний обсяг {count} менший за нижню межу {lower}."
    elif count < upper:
        status = "потребує уточнення формулювання ТЗ"
        explanation = (f"Фактичний обсяг {count} досягає нижньої межі {lower}, "
                       f"але менший за верхнє значення {upper} у формулюванні «мінімально {lower}–{upper}». "
                       "У цьому положенні ТЗ є неоднозначність інтервалу; вимогу не переосмислено.")
    else:
        status = "відповідає вимозі щодо обсягу"
        explanation = f"Фактичний обсяг {count} не менший за обидва значення {lower} і {upper}."
    return {"clause": clause, "requirement": requirement, "count": count,
            "status": status, "explanation": explanation}


def check_file_volume(filename: str, data: bytes, component: str,
                      *, pdf_page_count: int | None = None) -> dict[str, Any]:
    """Перевірити обсяг одного файлу за явно заданим компонентом уроку.

    component: 'worksheet', 'presentation' або 'teacher_guide'.
    Для PDF тип компонента НЕ вгадується за назвою файлу.
    Для teacher_guide ТЗ задає обсяг за чверть/курсовою сукупністю,
    тому один окремий урок не оцінюється за квартальним мінімумом.
    """
    if component not in ("worksheet", "presentation", "teacher_guide"):
        raise ValueError("component: worksheet, presentation або teacher_guide")
    extent = count_extent(filename, data, pdf_page_count=pdf_page_count)
    if component == "worksheet":
        rules = WORKSHEET_RULES
        if extent["unit"] != "сторінки":
            raise ValueError("Робочий аркуш має перевірятися за кількістю сторінок")
    elif component == "presentation":
        rules = PRESENTATION_RULES
        # PDF презентації також рахуються як слайди, якщо кожна сторінка є одним слайдом.
        # Цю відповідність потрібно підтвердити, а не припускати за розширенням.
        if extent["format"] == "PDF":
            return {"filename": filename, "component": component, "extent": extent,
                    "checks": [], "note": "PDF: кількість сторінок визначена; потрібно підтвердити, що 1 сторінка = 1 слайд, перед застосуванням норм слайдів."}
        if extent["unit"] != "слайди":
            raise ValueError("Для презентації потрібен PPTX або підтверджена PDF-версія слайдів")
    else:
        return {"filename": filename, "component": component, "extent": extent,
                "checks": [], "note": "Пункти 3.2 та 8.1 задають обсяг посібника за чверть і містять винятки; перевірка окремого файлу не підмінює перевірку всього квартального комплекту."}
    checks = [_evaluate_rule(extent["count"], *rule) for rule in rules]
    return {"filename": filename, "component": component, "extent": extent,
            "checks": checks, "note": "Кожне формулювання ТЗ перевірено окремо без його зміни."}


def check_presentation_pdf(filename: str, data: bytes, *, one_page_one_slide: bool) -> dict[str, Any]:
    """Явне підтвердження відповідності PDF-сторінок слайдам."""
    extent = count_extent(filename, data)
    if extent["format"] != "PDF":
        raise ValueError("Очікується PDF-презентація")
    if not one_page_one_slide:
        return {"filename": filename, "component": "presentation", "extent": extent,
                "checks": [], "note": "Не встановлено співвідношення сторінок PDF і слайдів."}
    return {"filename": filename, "component": "presentation", "extent": extent,
            "checks": [_evaluate_rule(extent["count"], *rule) for rule in PRESENTATION_RULES],
            "note": "Підтверджено: одна сторінка PDF відповідає одному слайду."}
