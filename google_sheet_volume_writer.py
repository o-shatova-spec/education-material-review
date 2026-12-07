"""Безпечний запис кількості сторінок/слайдів у таблицю A:H без Gemini.

Шаблон: «Матеріали уроків»: A галузь/назва блоку, B урок, C:H кількісні значення.
Норми: «Норми ТЗ»: рядки 2:7 відповідають колонкам C:H, B мінімум, C максимум.
Інші аркуші/колонки/формули не змінюються.
"""
from collections import defaultdict
from googleapiclient.discovery import build
from google.oauth2.credentials import Credentials

SHEET_ID = '147ifczctH1P2f7sxP7VL2aZ36mh8PKL7-oePqnhvNCU'
DATA_TAB = 'Матеріали уроків'
NORM_TAB = 'Норми ТЗ'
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
        return n if n.is_integer() else n
    except (TypeError, ValueError):
        return None


def _field(row, i):
    return row[i] if i < len(row) else ''


def _label(subject, grade):
    return f'{subject.strip()} — {int(grade)} клас'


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
    return dict(sorted(grouped.items())), errors


def _norms(api):
    try:
        result = api.spreadsheets().values().get(
            spreadsheetId=SHEET_ID,
            range=f'{_quoted(NORM_TAB)}!B2:C7',
        ).execute().get('values', [])
    except Exception as exc:
        # Якщо аркуша норм немає, обсяги все одно записуємо, але не фарбуємо.
        # Помилки автентифікації/доступу не приховуємо.
        if getattr(getattr(exc, 'resp', None), 'status', None) == 400:
            return {col: (None, None) for col in COLS}
        raise RuntimeError('Не вдалося прочитати «Норми ТЗ»; перевірте права Google Sheets.') from exc
    padded = result + [[] for _ in range(max(0, 6 - len(result)))]
    return {
        COLS[i]: (_number(_field(padded[i], 0)), _number(_field(padded[i], 1)))
        for i in range(6)
    }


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
        if current and current.casefold() == label.casefold():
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
    norms = _norms(api)
    # Записуємо тільки заплановані порожні клітинки; C:H не переписуємо формулами.
    data = [{'range': f'{_quoted(DATA_TAB)}!{cell}', 'values': [[value]]}
            for cell, value, _, _ in updates]
    api.spreadsheets().values().batchUpdate(
        spreadsheetId=SHEET_ID,
        body={'valueInputOption': 'RAW', 'data': data},
    ).execute()
    # Підсвічування лише клітинок, які щойно заповнилися; норми з Google Таблиці.
    requests = []
    for cell, value, col, rowno in updates:
        if col not in ('E', 'F', 'G', 'H'):
            continue
        low, high = norms[col]
        if low is None and high is None:
            continue
        if low is not None and value < low or high is not None and value > high:
            color = {'red': 1.0, 'green': 0.78, 'blue': 0.78}
        else:
            color = {'red': 0.84, 'green': 0.96, 'blue': 0.87}
        requests.append({'repeatCell': {
            'range': {'sheetId': sheet_id, 'startRowIndex': rowno - 1,
                      'endRowIndex': rowno, 'startColumnIndex': ord(col)-65,
                      'endColumnIndex': ord(col)-64},
            'cell': {'userEnteredFormat': {'backgroundColor': color}},
            'fields': 'userEnteredFormat.backgroundColor',
        }})
    # Відокремлюємо новий курс так само, як у зразку: верхня лінія блоку.
    for cell, value, col, rowno in updates:
        if col is None and cell.startswith('A') and isinstance(value, str):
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
    return {'written': len(updates), 'message': 'Записано за структурою A:H. Інші уроки не змінено.'}
