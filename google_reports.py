"""Створення двох окремих звітів у Google Docs.

Цей модуль НЕ виконує експертизу і НЕ визначає вимог ТЗ.
Він оформлює лише дані, які передав застосунок після перевірки.

Потрібні авторизовані Google OAuth credentials з відповідними дозволами.
Папка повинна бути доступна цим credentials (одного folder_id недостатньо).
"""

from __future__ import annotations

from typing import Any, Mapping, Sequence

from googleapiclient.discovery import build

GOOGLE_DOCS_MIME = "application/vnd.google-apps.document"


def _utf16_length(value: str) -> int:
    """Індекси Google Docs рахуються в UTF-16, а не в символах Python."""
    return len(value.encode("utf-16-le")) // 2


def _render_report(report: Mapping[str, Any]) -> tuple[str, list[tuple[int, int, str]]]:
    """Перетворити готовий звіт на текст і діапазони для заголовків.

    Очікувана структура:
        {"title": str,
         "metadata": {"Курс": "...", "Клас": "..."},
         "sections": [{"heading": str, "paragraphs": [str, ...]}, ...]}
    """
    title = str(report.get("title", "")).strip()
    if not title:
        raise ValueError("У звіті відсутня назва (title)")
    segments: list[str] = []
    headings: list[tuple[int, int, str]] = []
    position = 1  # Google Docs: перший доступний індекс тексту

    def append_line(value: str, style: str | None = None) -> None:
        nonlocal position
        line = str(value).strip() + "\n"
        start = position
        segments.append(line)
        position += _utf16_length(line)
        if style:
            headings.append((start, position, style))

    append_line(title, "TITLE")
    append_line("")

    metadata = report.get("metadata") or {}
    if not isinstance(metadata, Mapping):
        raise ValueError("Поле metadata має бути словником")
    for label, value in metadata.items():
        append_line(f"{label}: {value}")
    if metadata:
        append_line("")

    sections = report.get("sections") or []
    if not isinstance(sections, (list, tuple)):
        raise ValueError("Поле sections має бути списком")
    for number, section in enumerate(sections, start=1):
        if not isinstance(section, Mapping):
            raise ValueError("Кожен розділ має бути словником")
        heading = str(section.get("heading", "")).strip()
        if not heading:
            raise ValueError(f"У розділі {number} немає заголовка")
        append_line(f"{number}. {heading}", "HEADING_1")
        for paragraph in section.get("paragraphs") or []:
            if isinstance(paragraph, Mapping):
                # Не губимо доказову структуру зауваження.
                for key, value in paragraph.items():
                    append_line(f"{key}: {value}")
                append_line("")
            else:
                append_line(str(paragraph))
        append_line("")
    return "".join(segments), headings


def create_google_report(credentials: Any, folder_id: str, report: Mapping[str, Any]) -> str:
    """Створити один документ; повернути його URL тільки після успішного запису.

    credentials створюються в окремому OAuth-процесі застосунку.
    Модуль не читає secrets, не зберігає токени й не надає доступ до папок.
    """
    if not credentials:
        raise ValueError("Google OAuth credentials не передані")
    if not isinstance(folder_id, str) or not folder_id.strip():
        raise ValueError("Не вказано ID папки Google Drive")

    text, heading_ranges = _render_report(report)
    drive = build("drive", "v3", credentials=credentials, cache_discovery=False)
    docs = build("docs", "v1", credentials=credentials, cache_discovery=False)
    file_metadata = {
        "name": str(report["title"]),
