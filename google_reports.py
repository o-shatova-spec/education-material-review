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
        "mimeType": GOOGLE_DOCS_MIME,
        "parents": [folder_id.strip()],
    }
    # Документ створюється одразу в цільовій папці.
    created = drive.files().create(body=file_metadata, fields="id,webViewLink").execute()
    document_id = created["id"]

    requests = [
        {"insertText": {"location": {"index": 1}, "text": text}},
        {"updateTextStyle": {
            "range": {"startIndex": 1, "endIndex": 1 + _utf16_length(text)},
            "textStyle": {
                "weightedFontFamily": {"fontFamily": "Times New Roman"},
                "fontSize": {"magnitude": 14, "unit": "PT"},
                "foregroundColor": {"color": {"rgbColor": {"red": 0, "green": 0, "blue": 0}}},
            },
            "fields": "weightedFontFamily,fontSize,foregroundColor",
        }},
    ]
    for start, end, style in heading_ranges:
        requests.append({"updateParagraphStyle": {
            "range": {"startIndex": start, "endIndex": end},
            "paragraphStyle": {"namedStyleType": style},
            "fields": "namedStyleType",
        }})
    # Якщо Google Docs відмовив під час запису, не повідомляємо про успіх.
    docs.documents().batchUpdate(documentId=document_id, body={"requests": requests}).execute()
    return created.get("webViewLink") or f"https://docs.google.com/document/d/{document_id}/edit"


def create_two_reports(
    credentials: Any,
    folder_id: str,
    expert_report: Mapping[str, Any],
    technical_report: Mapping[str, Any],
) -> dict[str, str]:
    """Створити два незалежні Google Docs; без автоматичного вигадування висновків."""
    if expert_report.get("title") == technical_report.get("title"):
        raise ValueError("Два звіти повинні мати різні назви")
    result = {}
    result["expert"] = create_google_report(credentials, folder_id, expert_report)
    result["technical"] = create_google_report(credentials, folder_id, technical_report)
    return result


FOLDER_MIME = "application/vnd.google-apps.folder"


def find_or_create_folder(drive, parent_id: str, name: str) -> str:
    """Знайти папку або створити її, якщо вона відсутня."""
    name = name.strip()
    if not name:
        raise ValueError("Назва папки не може бути порожньою")

    # Екранування спеціальних символів для запиту Drive API.
    safe_name = name.replace("\\", "\\\\").replace("'", "\\'")

    query = (
        f"'{parent_id}' in parents "
        f"and name = '{safe_name}' "
        f"and mimeType = '{FOLDER_MIME}' "
        "and trashed = false"
    )

    existing = drive.files().list(
        q=query,
        fields="nextPageToken,files(id,name)",
        pageSize=100,
    ).execute()

    folders = existing.get("files", [])

    if folders:
        return folders[0]["id"]

    created = drive.files().create(
        body={
            "name": name,
            "mimeType": FOLDER_MIME,
            "parents": [parent_id],
        },
        fields="id",
    ).execute()

    return created["id"]


def create_lesson_folders(
    credentials,
    root_folder_id: str,
    subject: str,
    grade: int,
    lesson: str,
) -> str:
    """Створити структуру предмет / клас / урок."""
    if not subject.strip() or not lesson.strip():
        raise ValueError("Необхідно вказати предмет і назву уроку")

    drive = build(
        "drive",
        "v3",
        credentials=credentials,
        cache_discovery=False,
    )

    subject_id = find_or_create_folder(
        drive, root_folder_id, subject
    )

    grade_id = find_or_create_folder(
        drive, subject_id, f"{grade} клас"
    )

    lesson_id = find_or_create_folder(
        drive, grade_id, lesson
    )

    return lesson_id

