"""Оформлення готових звітів. Не виконує експертизу та не змінює ТЗ."""
from __future__ import annotations
from typing import Any, Mapping
from io import BytesIO
import hashlib
import json
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload

GOOGLE_DOCS_MIME = 'application/vnd.google-apps.document'
FOLDER_MIME = 'application/vnd.google-apps.folder'
SHEETS_MIME = 'application/vnd.google-apps.spreadsheet'
XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'


def _utf16_length(value: str) -> int:
    return len(value.encode('utf-16-le')) // 2


def _render_report(report: Mapping[str, Any]):
    title = str(report.get('title', '')).strip()
    if not title:
        raise ValueError('У звіті відсутня назва (title)')
    segments, headings = [], []
    position = 1
    def append_line(value, style=None):
        nonlocal position
        line = str(value).strip() + '\n'
        start = position
        segments.append(line)
        position += _utf16_length(line)
        if style:
            headings.append((start, position, style))
    append_line(title, 'TITLE')
    append_line('')
    metadata = report.get('metadata') or {}
    if not isinstance(metadata, Mapping):
        raise ValueError('Поле metadata має бути словником')
    for label, value in metadata.items():
        append_line(f'{label}: {value}')
    if metadata:
        append_line('')
    sections = report.get('sections') or []
    if not isinstance(sections, (list, tuple)):
        raise ValueError('Поле sections має бути списком')
    for number, section in enumerate(sections, 1):
        if not isinstance(section, Mapping):
            raise ValueError('Кожен розділ має бути словником')
        heading = str(section.get('heading', '')).strip()
        if not heading:
            raise ValueError(f'У розділі {number} немає заголовка')
        append_line(f'{number}. {heading}', 'HEADING_1')
        for paragraph in section.get('paragraphs') or []:
            if isinstance(paragraph, Mapping):
                for key, value in paragraph.items():
                    append_line(f'{key}: {value}')
                append_line('')
            else:
                append_line(paragraph)
        append_line('')
    return ''.join(segments), headings


def _escape(value):
    return str(value).replace('\\', '\\\\').replace("'", "\\'")


def _drive(credentials, folder_id):
    if not credentials or not isinstance(folder_id, str) or not folder_id.strip():
        raise ValueError('Потрібні Google credentials та ID папки')
    return build('drive', 'v3', credentials=credentials, cache_discovery=False)


def _find(drive, query):
    files, token = [], None
    while True:
        response = drive.files().list(q=query, fields='nextPageToken,files(id,name,webViewLink,appProperties)', pageSize=100, pageToken=token, supportsAllDrives=True, includeItemsFromAllDrives=True).execute(num_retries=3)
        files.extend(response.get('files', []))
        token = response.get('nextPageToken')
        if not token:
            return files


def _existing(drive, folder_id, mime, digest):
    query = f"'{_escape(folder_id)}' in parents and trashed = false and mimeType = '{mime}' and appProperties has {{ key='reportHash' and value='{digest}' }} and appProperties has {{ key='reportState' and value='complete' }}"
    matches = _find(drive, query)
    if len(matches) > 1:
        raise ValueError('Виявлено кілька однакових звітів у папці; потрібна перевірка.')
    return matches[0] if matches else None


def _create(drive, folder_id, title, mime, digest, media=None):
    args = dict(body={'name': title, 'mimeType': mime, 'parents': [folder_id], 'appProperties': {'reportHash': digest, 'reportState': 'pending'}}, fields='id,webViewLink', supportsAllDrives=True)
    if media is not None:
        args['media_body'] = media
    return drive.files().create(**args).execute()


def _complete(drive, file_id, digest):
    drive.files().update(fileId=file_id, body={'appProperties': {'reportHash': digest, 'reportState': 'complete'}}, supportsAllDrives=True).execute(num_retries=3)


def _cleanup(drive, file_id):
    try:
        drive.files().update(fileId=file_id, body={'trashed': True}, supportsAllDrives=True).execute()
    except Exception:
        pass  # Не маскуємо початкову помилку; незавершений файл не буде повторно використано.


def create_google_report(credentials: Any, folder_id: str, report: Mapping[str, Any]) -> str:
    text, headings = _render_report(report)
    drive = _drive(credentials, folder_id)
    docs = build('docs', 'v1', credentials=credentials, cache_discovery=False)
    digest = hashlib.sha256(text.encode()).hexdigest()
    existing = _existing(drive, folder_id, GOOGLE_DOCS_MIME, digest)
    if existing:
        return existing.get('webViewLink') or f"https://docs.google.com/document/d/{existing['id']}/edit"
    created = _create(drive, folder_id, str(report['title']), GOOGLE_DOCS_MIME, digest)
    document_id = created['id']
    requests = [{'insertText': {'location': {'index': 1}, 'text': text}}]
    for start, end, style in headings:
        requests.append({'updateParagraphStyle': {'range': {'startIndex': start, 'endIndex': end}, 'paragraphStyle': {'namedStyleType': style}, 'fields': 'namedStyleType'}})
    requests.append({'updateTextStyle': {'range': {'startIndex': 1, 'endIndex': 1 + _utf16_length(text)}, 'textStyle': {'weightedFontFamily': {'fontFamily': 'Times New Roman'}, 'fontSize': {'magnitude': 14, 'unit': 'PT'}, 'foregroundColor': {'color': {'rgbColor': {'red': 0, 'green': 0, 'blue': 0}}}}, 'fields': 'weightedFontFamily,fontSize,foregroundColor'}})
    try:
        docs.documents().batchUpdate(documentId=document_id, body={'requests': requests}).execute()
        _complete(drive, document_id, digest)
    except Exception:
        _cleanup(drive, document_id)
        raise
    return created.get('webViewLink') or f'https://docs.google.com/document/d/{document_id}/edit'


def create_two_reports(credentials, folder_id, expert_report, technical_report):
    if expert_report.get('title') == technical_report.get('title'):
        raise ValueError('Два звіти повинні мати різні назви')
    return {'expert': create_google_report(credentials, folder_id, expert_report), 'technical': create_google_report(credentials, folder_id, technical_report)}


def find_or_create_folder(drive, parent_id: str, name: str) -> str:
    name = name.strip()
    if not name or not parent_id:
        raise ValueError('Потрібні назва та ID батьківської папки')
    folders = _find(drive, f"'{_escape(parent_id)}' in parents and name = '{_escape(name)}' and mimeType = '{FOLDER_MIME}' and trashed = false")
    if len(folders) > 1:
        raise ValueError(f'Знайдено кілька папок з назвою {name}')
    if folders:
        return folders[0]['id']
    return drive.files().create(body={'name': name, 'mimeType': FOLDER_MIME, 'parents': [parent_id]}, fields='id', supportsAllDrives=True).execute()['id']


def create_lesson_folders(credentials, root_folder_id: str, subject: str, grade: int, lesson: str) -> str:
    if not subject.strip() or not lesson.strip():
        raise ValueError('Необхідно вказати предмет і назву уроку')
    drive = _drive(credentials, root_folder_id)
    subject_id = find_or_create_folder(drive, root_folder_id, subject)
    grade_id = find_or_create_folder(drive, subject_id, f'{grade} клас')
    return find_or_create_folder(drive, grade_id, lesson)


def save_excel_report(credentials, folder_id: str, filename: str, excel_data: bytes) -> str:
    """Зберегти готовий XLSX без зміни його вмісту."""
    from openpyxl import load_workbook
    if not isinstance(excel_data, bytes) or not filename.lower().endswith('.xlsx'):
        raise ValueError('Очікується XLSX у байтах')
    wb = load_workbook(BytesIO(excel_data), read_only=True)
    wb.close()
    drive = _drive(credentials, folder_id)
    digest = hashlib.sha256(filename.encode() + b'\0' + excel_data).hexdigest()
    found = _existing(drive, folder_id, XLSX_MIME, digest)
    if found:
        return found.get('webViewLink') or f"https://drive.google.com/file/d/{found['id']}/view"
    created = _create(drive, folder_id, filename, XLSX_MIME, digest, MediaIoBaseUpload(BytesIO(excel_data), mimetype=XLSX_MIME, resumable=False))
    try:
        _complete(drive, created['id'], digest)
    except Exception:
        _cleanup(drive, created['id'])
        raise
    return created.get('webViewLink') or f"https://drive.google.com/file/d/{created['id']}/view"


def create_structured_sheet_report(credentials, folder_id: str, title: str, tables: Mapping[str, Any]) -> str:
    """Створити Google Sheets з готових таблиць: назва аркуша -> рядки (з заголовком)."""
    if not title.strip() or not tables:
        raise ValueError('Потрібні назва звіту та таблиці')
    normalized = {}
    for name, rows in tables.items():
        if not isinstance(name, str) or not name.strip() or len(name) > 100 or any(c in name for c in ':\\/?*[]'):
            raise ValueError(f'Некоректна назва аркуша: {name}')
        if name.casefold() in [n.casefold() for n in normalized]:
            raise ValueError('Назви аркушів мають бути унікальними')
        normalized[name] = []
        for row in rows:
            if not isinstance(row, (list, tuple)):
                raise ValueError('Рядок таблиці має бути списком значень')
            normalized[name].append(['' if v is None else v if isinstance(v, (str, int, float, bool)) else str(v) for v in row])
    digest = hashlib.sha256(json.dumps([title, normalized], ensure_ascii=False, allow_nan=False).encode()).hexdigest()
    drive = _drive(credentials, folder_id)
    sheets = build('sheets', 'v4', credentials=credentials, cache_discovery=False)
    found = _existing(drive, folder_id, SHEETS_MIME, digest)
    if found:
        return found.get('webViewLink') or f"https://docs.google.com/spreadsheets/d/{found['id']}/edit"
    created = _create(drive, folder_id, title, SHEETS_MIME, digest)
    sid = created['id']
    try:
        info = sheets.spreadsheets().get(spreadsheetId=sid, fields='sheets(properties(sheetId,title))').execute()
        requests = []
        for i, (name, rows) in enumerate(normalized.items()):
            props = {'title': name, 'gridProperties': {'rowCount': max(2, len(rows)), 'columnCount': max(1, max(map(len, rows), default=1)), 'frozenRowCount': 1}}
            if i == 0:
                props['sheetId'] = info['sheets'][0]['properties']['sheetId']
                requests.append({'updateSheetProperties': {'properties': props, 'fields': 'title,gridProperties'}})
            else:
                requests.append({'addSheet': {'properties': props}})
        sheets.spreadsheets().batchUpdate(spreadsheetId=sid, body={'requests': requests}).execute()
        values = [{'range': "'" + name.replace("'", "''") + "'!A1", 'values': rows} for name, rows in normalized.items() if rows]
        if values:
            sheets.spreadsheets().values().batchUpdate(spreadsheetId=sid, body={'valueInputOption': 'RAW', 'data': values}).execute()
        _complete(drive, sid, digest)
    except Exception:
        _cleanup(drive, sid)
        raise
    return created.get('webViewLink') or f'https://docs.google.com/spreadsheets/d/{sid}/edit'
