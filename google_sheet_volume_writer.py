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


def _normalize_name(value):
    """Нормалізація пробілів/тире для порівняння, не для відображення."""
    value = str(value or '').casefold().replace('–', '—').replace('-', '—')
    return ' '.join(value.split())


def _matches_group(marker, label, subject, grade):
    """Не змішуємо однакові номери уроків різних предметів або класів."""
    normalized = _normalize_name(marker)
    if normalized == _normalize_name(label):
        return True
    # Єдина явно відома історична скорочена назва. Ніякої нечіткої
    # автоматичної відповідності «математика» / «алгебра» тощо.
    return (normalized == 'укр мова — 11 клас'
            and int(grade) == 11
            and _normalize_name(subject) in (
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
    rows = api.spreadsheets().values().get(
        spreadsheetId=SHEET_ID, range=f'{_quoted(DATA_TAB)}!A1:H3000'
    ).execute().get('values', [])
    if len(rows) < 2 or str(_field(rows[0], 0)).strip() != 'Освітня галузь' or \
            str(_field(rows[0], 1)).strip() != 'Номер уроку':
        raise RuntimeError('Заголовки аркуша відрізняються від шаблону. Запис зупинено.')

    label = _label(subject, grade)
    # A може містити назву лише на першому рядку блоку;
    # наступні рядки успадковують ПОТОЧНУ назву до початку нового блоку.
    current_marker = ''
    targets = defaultdict(list)
    for rowno, row in enumerate(rows[2:], 3):
        marker = str(_field(row, 0)).strip()
        if marker:
            current_marker = marker
        if not current_marker or not _matches_group(current_marker, label, subject, grade):
            continue
        lesson = _number(_field(row, 1))
        if lesson is not None and lesson.is_integer() and lesson >= 1:
            targets[int(lesson)].append((rowno, row))

    # Ніколи не перевикористовуємо рядки іншого курсу.
    next_row = max(len(rows) + 1, 3)
    first_new_row = True
    changes, issues, conflicts = [], [], []
    for lesson, counts in sorted(grouped.items()):
        matches = targets.get(lesson, [])
        if len(matches) > 1:
            addresses = ', '.join(str(rowno) for rowno, _ in matches)
            issues.append(f'Урок {lesson} ({label}): повтори в рядках {addresses}. '
                          'Потрібна ручна перевірка перед записом.')
            continue
        if matches:
            rowno, old = matches[0]
            # Відомий короткий заголовок можна уточнити без втручання в числа.
            if _normalize_name(_field(old, 0)) == 'укр мова — 11 клас':
                changes.append((f'A{rowno}', label))
        else:
            rowno, old = next_row, []
            next_row += 1
            changes.append((f'B{rowno}', lesson))
            if first_new_row:
                changes.append((f'A{rowno}', label))
                first_new_row = False

        for col, new_value in sorted(counts.items()):
            address = f'{col}{rowno}'
            old_value = _field(old, ord(col) - 65)
            if old_value == '':
                changes.append((address, new_value))
            elif _number(old_value) != new_value:
                conflicts.append({
                    'Предмет і клас': label,
                    'Урок': lesson,
                    'Клітинка': address,
                    'У таблиці': old_value,
                    'Новий підрахунок': new_value,
                    'Рішення': 'Не перезаписано; перевірити файл',
                })
    return changes, issues, conflicts

def preview(access_token, volume_rows, subject, grade):
    grouped, errors = prepare_rows(volume_rows, subject, grade)
    if not grouped:
        return {'proposed': [], 'issues': errors or ['Немає уроків для запису.'],
                'conflicts': [], 'ready': False}
    api = _service(access_token)
    changes, issues, conflicts = _plan(api, grouped, subject, grade)
    return {
        'proposed': [{'Клітинка': address, 'Нове значення': value}
                     for address, value in changes],
        'issues': errors + issues,
        'conflicts': conflicts,
        'ready': not (errors or issues or conflicts),
    }


def write(access_token, volume_rows, subject, grade):
    grouped, errors = prepare_rows(volume_rows, subject, grade)
    if errors:
        raise ValueError('; '.join(errors))
    if not grouped:
        raise ValueError('Немає уроків для запису.')
    api = _service(access_token)
    # Повторне читання перед фактичним записом захищає від застарілого preview.
    changes, issues, conflicts = _plan(api, grouped, subject, grade)
    if issues or conflicts:
        details = issues + [
            f"Урок {c['Урок']}, {c['Клітинка']}: було {c['У таблиці']}, "
            f"новий підрахунок {c['Новий підрахунок']}"
            for c in conflicts
        ]
        raise ValueError('Запис зупинено; є розбіжності: ' + '; '.join(details))
    if not changes:
        return {'written': 0, 'message': 'Усі значення вже є в таблиці; змін не потрібно.'}
    data = [{'range': f'{_quoted(DATA_TAB)}!{address}', 'values': [[value]]}
            for address, value in changes]
    api.spreadsheets().values().batchUpdate(
        spreadsheetId=SHEET_ID,
        body={'valueInputOption': 'RAW', 'data': data},
    ).execute()
    # НЕ додаємо межі / заливку: оформлення контролює Google Sheets.
    return {'written': len(changes),
            'message': f'Записано {len(changes)} клітинок у A:H. '
                       'Наявні значення не перезаписані.'}
