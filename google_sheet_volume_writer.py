"""Запис результатів підрахунку в A:H без Gemini.

Колір визначають уже налаштовані правила умовного форматування Google Sheets.
Наявні значення не перезаписуються; ненадані формати не підміняються.
"""
from collections import defaultdict
import re
from googleapiclient.discovery import build
from google.oauth2.credentials import Credentials

SHEET_ID = '147ifczctH1P2f7sxP7VL2aZ36mh8PKL7-oePqnhvNCU'
DATA_TAB = 'Матеріали уроків'
COLS = 'CDEFGH'


def _service(access_token):
    if not access_token:
        raise RuntimeError('Не знайдено Google access token. Увійдіть через Google повторно.')
    return build('sheets', 'v4', credentials=Credentials(token=access_token), cache_discovery=False)


def _quoted(name):
    return "'" + name.replace("'", "''") + "'"


def _number(value):
    if value is None or isinstance(value, bool):
        return None
    try:
        if value == '':
            return None
        n = float(value)
        return n
    except (TypeError, ValueError):
        return None


def _field(row, i):
    return row[i] if i < len(row) else ''


def _label(subject, grade):
    name = subject.strip()
    # Поле «Клас» окреме: не допускаємо назви «11 клас — 11 клас».
    if re.search(rf'(?:[,—–-]\s*)?{int(grade)}\s*клас\s*$', name, re.IGNORECASE):
        name = re.sub(rf'(?:[,—–-]\s*)?{int(grade)}\s*клас\s*$', '', name, flags=re.IGNORECASE).rstrip(' ,—–-')
    return f'{name} — {int(grade)} клас'


def prepare_rows(items, subject, grade):
    """Групує файли по уроку. Відкидає невідомий обсяг; конфлікти блокують запис."""
    if not subject.strip():
        raise ValueError('Вкажіть назву навчального предмета.')
    grouped = defaultdict(dict)
    errors = []
    for item in items:
        lesson = item.get('Урок')
        count = _number(item.get('Обсяг'))
        column = item.get('Колонка Google Таблиці')
        if not isinstance(lesson, int) or lesson < 1:
            errors.append(f"{item.get('Назва файлу', '')}: номер уроку не встановлено")
            continue
        # Урок існує, навіть якщо файл не підраховано: номер не губимо.
        grouped.setdefault(lesson, {})
        if column not in COLS:
            errors.append(f"{item.get('Назва файлу', '')}: тип/формат матеріалу не розпізнано")
            continue
        if count is None:
            # Не стираємо існуючі значення та не перетворюємо None на нуль.
            continue
        if count < 0 or not float(count).is_integer():
            errors.append(f"{item.get('Назва файлу', '')}: некоректний обсяг")
            continue
        count = int(count)
        if column in grouped[lesson] and grouped[lesson][column] != count:
            errors.append(f'Урок {lesson}, колонка {column}: різні значення у двох файлах')
            continue
        grouped[lesson][column] = count
    if grouped:
        # У межах фактично знайденого діапазону відсутні номери = відсутні уроки.
        # Колонки C:H для них не заповнюємо нулями. Google Sheets підсвітить їх червоним.
        for lesson in range(min(grouped), max(grouped) + 1):
            grouped.setdefault(lesson, {})
    return dict(sorted(grouped.items())), errors


def _matches_group(marker, label, subject, grade):
    """Розпізнавання назви блоку, зокрема одного раніше збереженого скорочення."""
    normalized = ' '.join(marker.casefold().split())
    if normalized == ' '.join(label.casefold().split()):
        return True
    # Старий запис саме цього курсу, який уже є у A3 (попередня версія застосунку).
    return (normalized == 'укр мова — 11 клас'
            and int(grade) == 11
            and subject.strip().casefold() in (
                'українська мова та література (інтегрований)',
                'українська мова та література (інтегрований курс)',
            ))


def _plan(api, grouped, subject, grade):
    info = api.spreadsheets().get(
        spreadsheetId=SHEET_ID,
        fields='sheets(properties(sheetId,title))',
    ).execute()
    matches = [s['properties'] for s in info.get('sheets', [])
               if s.get('properties', {}).get('title') == DATA_TAB]
    if len(matches) != 1:
        raise RuntimeError('Не знайдено єдиний аркуш «Матеріали уроків».')
    sheet_id = matches[0]['sheetId']
    rows = api.spreadsheets().values().get(
        spreadsheetId=SHEET_ID, range=f'{_quoted(DATA_TAB)}!A1:H3000'
    ).execute().get('values', [])
    if len(rows) < 2 or str(_field(rows[0], 0)).strip() != 'Освітня галузь' or \
            str(_field(rows[0], 1)).strip() != 'Номер уроку':
        raise RuntimeError('Заголовки аркуша відрізняються від наданого шаблону. Запис зупинено.')
    label = _label(subject, grade)
    groups = []
    current = None
    for rowno, row in enumerate(rows[2:], 3):
        marker = str(_field(row, 0)).strip()
        if marker:
            current = marker
        if current and _matches_group(current, label, subject, grade):
            lesson = _number(_field(row, 1))
            if lesson is not None and lesson.is_integer():
                groups.append((rowno, int(lesson), row))
    targets = defaultdict(list)
    for rowno, lesson, row in groups:
        targets[lesson].append((rowno, row))
    next_row = max(len(rows) + 1, 3)
    new_section = True
    updates, issues = [], []
    for lesson, values in grouped.items():
        found = targets.get(lesson, [])
        if len(found) > 1:
            issues.append(f'Урок {lesson}: знайдено кілька рядків у блоці {label}')
            continue
        if found:
            rowno, old = found[0]
            label_to_write = None
            # Уточнюємо лише встановлене старе скорочення, не змінюючи значень.
            if str(_field(old, 0)).strip().casefold() == 'укр мова — 11 клас' \
                    and _matches_group(str(_field(old, 0)), label, subject, grade):
                updates.append((f'A{rowno}', label, None, rowno))
        else:
            rowno, old = next_row, []
            next_row += 1
            label_to_write = label if new_section else ''
            new_section = False
        for col, number in values.items():
            existing = _field(old, ord(col) - 65)
            if existing != '' and _number(existing) != number:
                issues.append(f'Урок {lesson}: {col}{rowno} уже містить інше значення ({existing}); не перезаписано')
                continue
            if existing == '':
                updates.append((f'{col}{rowno}', number, col, rowno))
        if not found:
            # Навіть якщо values порожній (пропущена папка уроку), записуємо B.
            # Порожні C:H залишаться порожніми для червоного правила.
            updates.append((f'B{rowno}', lesson, None, rowno))
            if label_to_write:
                updates.append((f'A{rowno}', label_to_write, None, rowno))
    return sheet_id, updates, issues


def preview(access_token, volume_rows, subject, grade):
    grouped, errors = prepare_rows(volume_rows, subject, grade)
    if not grouped:
        return {'proposed': [], 'issues': errors or ['Немає значень для запису.'], 'ready': False}
    api = _service(access_token)
    sheet_id, changes, issues = _plan(api, grouped, subject, grade)
    # Немає жодної модифікації на цьому етапі.
    return {
        'proposed': [{'Клітинка': a, 'Нове значення': b} for a, b, _, _ in changes],
        'issues': errors + issues,
        'ready': not(errors or issues),
    }


def write(access_token, volume_rows, subject, grade):
    grouped, errors = prepare_rows(volume_rows, subject, grade)
    if errors:
        raise ValueError('; '.join(errors))
    if not grouped:
        raise ValueError('Немає визначених обсягів для запису.')
    api = _service(access_token)
    sheet_id, updates, issues = _plan(api, grouped, subject, grade)
    if issues:
        raise ValueError('Запис зупинено: ' + '; '.join(issues))
    if not updates:
        return {'written': 0, 'message': 'Усі значення вже є в таблиці; змін не потрібно.'}
    # Умовне форматування вже створено в Google Таблиці на C3:H1000.
    # Тут пишемо лише числа/назви; прямі кольори не перекривають правил.
    data = [{'range': f'{_quoted(DATA_TAB)}!{cell}', 'values': [[value]]}
            for cell, value, _, _ in updates]
    api.spreadsheets().values().batchUpdate(
        spreadsheetId=SHEET_ID,
        body={'valueInputOption': 'RAW', 'data': data},
    ).execute()
    requests = []
    # Відокремлюємо новий курс так само, як у зразку: верхня лінія блоку.
    for cell, value, col, rowno in updates:
        if col is None and cell.startswith('A') and isinstance(value, str) and rowno != 3:
            requests.append({'updateBorders': {
                'range': {'sheetId': sheet_id, 'startRowIndex': rowno - 1,
                          'endRowIndex': rowno, 'startColumnIndex': 0,
                          'endColumnIndex': 8},
                'top': {'style': 'SOLID_MEDIUM',
                        'color': {'red': 0.11, 'green': 0.23, 'blue': 0.40}},
            }})
            requests.append({'repeatCell': {
                'range': {'sheetId': sheet_id, 'startRowIndex': rowno - 1,
                          'endRowIndex': rowno, 'startColumnIndex': 0,
                          'endColumnIndex': 1},
                'cell': {'userEnteredFormat': {'textFormat': {'bold': True}}},
                'fields': 'userEnteredFormat.textFormat.bold',
            }})
    if requests:
        try:
            api.spreadsheets().batchUpdate(
                spreadsheetId=SHEET_ID, body={'requests': requests}
            ).execute()
        except Exception as exc:
            return {'written': len(updates), 'message':
                    'Числа записані, але оформлення кольорів/меж не виконано: '
                    f'{type(exc).__name__}: {exc}'}
    return {'written': len(updates), 'message': 'Значення записано до A:H. Кольори визначають правила Google Таблиці.'}
