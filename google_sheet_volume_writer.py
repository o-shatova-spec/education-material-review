"""Безпечний запис обсягів матеріалів у Google Sheets (A:H).

Конфліктні показники пропускаються, решта записується. Існуючі
значення не перезаписуються. Форматування не змінюється.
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
        return float(value)
    except (TypeError, ValueError):
        return None


def _field(row, i):
    return row[i] if i < len(row) else ''


def _label(subject, grade):
    name = subject.strip()
    if re.search(rf'(?:[,—–-]\s*)?{int(grade)}\s*клас\s*$', name, re.IGNORECASE):
        name = re.sub(rf'(?:[,—–-]\s*)?{int(grade)}\s*клас\s*$', '', name,
                      flags=re.IGNORECASE).rstrip(' ,—–-')
    return f'{name} — {int(grade)} клас'


def prepare_rows(items, subject, grade):
    """Повертає (уроки, попередження), без конфліктних клітинок.

    Якщо два файли дають різні значення одній клітинці, НЕ вибираємо
    перше навмання: цю клітинку виключаємо з будь-якого запису.
    """
    if not str(subject).strip():
        raise ValueError('Вкажіть назву навчального предмета.')
    grouped = defaultdict(dict)
    blocked = set()
    warnings = []
    for item in items:
        lesson = item.get('Урок')
        count = _number(item.get('Обсяг'))
        column = item.get('Колонка Google Таблиці')
        filename = item.get('Назва файлу', '')
        if not isinstance(lesson, int) or isinstance(lesson, bool) or lesson < 1:
            warnings.append(f'{filename}: номер уроку не встановлено; файл пропущено')
            continue
        grouped.setdefault(lesson, {})
        if column not in COLS:
            warnings.append(f'{filename}: тип/формат матеріалу не розпізнано; файл пропущено')
            continue
        if count is None:
            continue
        if count < 0 or not count.is_integer():
            warnings.append(f'{filename}: некоректний обсяг; файл пропущено')
            continue
        count = int(count)
        key = (lesson, column)
        if key in blocked:
            continue
        previous = grouped[lesson].get(column)
        if previous is not None and previous != count:
            blocked.add(key)
            del grouped[lesson][column]
            warnings.append(
                f'Урок {lesson}, колонка {column}: різні значення у двох файлах '
                f'({previous} і {count}); клітинку не записано'
            )
            continue
        grouped[lesson][column] = count
    if grouped:
        for lesson in range(min(grouped), max(grouped) + 1):
            grouped.setdefault(lesson, {})
    return dict(sorted(grouped.items())), warnings


def _normalize_name(value):
    value = str(value or '').casefold().replace('–', '—').replace('-', '—')
    return ' '.join(value.split())


def _matches_group(marker, label, subject, grade):
    normalized = _normalize_name(marker)
    if normalized == _normalize_name(label):
        return True
    return (normalized == 'укр мова — 11 клас'
            and int(grade) == 11
            and _normalize_name(subject) in (
                'українська мова та література (інтегрований)',
                'українська мова та література (інтегрований курс)',
            ))


def _plan(api, grouped, subject, grade):
    info = api.spreadsheets().get(
        spreadsheetId=SHEET_ID,
        fields='sheets(properties(sheetId,title,gridProperties(rowCount)))',
    ).execute()
    matches = [s['properties'] for s in info.get('sheets', [])
               if s.get('properties', {}).get('title') == DATA_TAB]
    if len(matches) != 1:
        raise RuntimeError('Не знайдено єдиний аркуш «Матеріали уроків».')
    max_rows = matches[0].get('gridProperties', {}).get('rowCount', 1000)
    rows = api.spreadsheets().values().get(
        spreadsheetId=SHEET_ID, range=f'{_quoted(DATA_TAB)}!A1:H3000'
    ).execute().get('values', [])
    if len(rows) < 2 or str(_field(rows[0], 0)).strip() != 'Освітня галузь' or \
            str(_field(rows[0], 1)).strip() != 'Номер уроку':
        raise RuntimeError('Заголовки аркуша відрізняються від шаблону. Запис зупинено.')

    label = _label(subject, grade)
    current_marker = ''
    targets = defaultdict(list)
    existing_group_rows = []
    for rowno, row in enumerate(rows[2:], 3):
        marker = str(_field(row, 0)).strip()
        if marker:
            current_marker = marker
        if not current_marker or not _matches_group(current_marker, label, subject, grade):
            continue
        # Рядки нового предмета визначаємо тільки за заголовком і номером.
        lesson = _number(_field(row, 1))
        if lesson is not None and lesson.is_integer() and lesson >= 1:
            targets[int(lesson)].append((rowno, row))
            existing_group_rows.append(rowno)

    # Нові уроки дописуються в кінець, не всередину чужого блоку.
    # Якщо блок предмета вже існує посеред таблиці, дописування після
    # інших предметів було б небезпечним: спершу вимагаємо ручної перевірки.
    next_row = max(len(rows) + 1, 3)
    is_new_group = not existing_group_rows
    first_new_row = True
    changes, issues, conflicts = [], [], []
    missing_lessons = [lesson for lesson in sorted(grouped) if not targets.get(lesson)]
    if missing_lessons and not is_new_group and max(existing_group_rows) < len(rows):
        issues.append(
            f'Блок «{label}» розміщений не наприкінці таблиці, а деяких уроків '
            'у ньому немає. Автоматичне дописування зупинено, щоб не '
            'змішати предмети.'
        )
        return [], issues, conflicts, max_rows

    for lesson, counts in sorted(grouped.items()):
        lesson_matches = targets.get(lesson, [])
        if len(lesson_matches) > 1:
            addresses = ', '.join(str(rowno) for rowno, _ in lesson_matches)
            issues.append(f'Урок {lesson} ({label}): повтори в рядках {addresses}; потрібна перевірка.')
            continue
        if lesson_matches:
            rowno, old = lesson_matches[0]
            if _normalize_name(_field(old, 0)) == 'укр мова — 11 клас':
                changes.append((f'A{rowno}', label))
        else:
            rowno, old = next_row, []
            next_row += 1
            changes.append((f'B{rowno}', lesson))
            if first_new_row and is_new_group:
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
    return changes, issues, conflicts, max_rows


def preview(access_token, volume_rows, subject, grade):
    grouped, warnings = prepare_rows(volume_rows, subject, grade)
    if not grouped:
        return {'proposed': [], 'issues': warnings or ['Немає уроків для запису.'],
                'conflicts': [], 'ready': False}
    api = _service(access_token)
    changes, issues, conflicts, max_rows = _plan(api, grouped, subject, grade)
    all_issues = warnings + issues
    return {
        'proposed': [{'Клітинка': address, 'Нове значення': value}
                     for address, value in changes],
        'issues': all_issues,
        'conflicts': conflicts,
        # ready=True означає, що безпечні зміни є і їх можна записати;
        # попередження щодо пропущених клітинок цьому не заважають.
        'ready': bool(changes) and not issues and
                 all(int(re.search(r'\d+$', address).group()) <= max_rows
                     for address, _ in changes),
    }


def write(access_token, volume_rows, subject, grade):
    grouped, warnings = prepare_rows(volume_rows, subject, grade)
    if not grouped:
        raise ValueError('Немає уроків для запису.')
    api = _service(access_token)
    # Повторне читання безпосередньо перед записом.
    changes, issues, conflicts, max_rows = _plan(api, grouped, subject, grade)
    if issues:
        raise ValueError('Запис зупинено через структуру таблиці: ' + '; '.join(issues))
    if not changes:
        return {'written': 0,
                'message': 'Нових безпечних значень немає.',
                'issues': warnings,
                'conflicts': conflicts}
    last_row = max(int(re.search(r'\d+$', address).group()) for address, _ in changes)
    if last_row > max_rows:
        raise ValueError(f'На аркуші лише {max_rows} рядків, а потрібно щонайменше '
                         f'{last_row}. Додайте рядки внизу Google-таблиці.')
    data = [{'range': f'{_quoted(DATA_TAB)}!{address}', 'values': [[value]]}
            for address, value in changes]
    result = api.spreadsheets().values().batchUpdate(
        spreadsheetId=SHEET_ID,
        body={'valueInputOption': 'RAW', 'data': data},
    ).execute()
    updated = result.get('totalUpdatedCells')
    if updated != len(changes):
        raise RuntimeError(f'Google Sheets підтвердив {updated} змін із {len(changes)}; '
                           'перевірте таблицю перед повторним записом.')
    return {'written': updated,
            'message': f'Записано {updated} клітинок. Наявні значення не перезаписані. '
                       f'Пропущено проблемних показників: {len(warnings) + len(conflicts)}.',
            'issues': warnings,
            'conflicts': conflicts}
