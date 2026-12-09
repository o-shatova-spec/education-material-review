"""Перевірка ТЗ для ТОТ (п. 3.2): пакет папок/ZIP, три таблиці.

Кількісні та форматні перевірки: локальний код.
Змістові перевірки: Gemini із перевірюваними буквальними доказами.
Жодних записів у Google Sheets або Drive.
"""
from __future__ import annotations

import base64
import hashlib
import os
import subprocess
import tempfile
import io
import json
import re
import time
from collections import defaultdict
from pathlib import PurePosixPath
from zipfile import BadZipFile, ZipFile

import httpx
import pandas as pd
import pymupdf
import streamlit as st
from docx import Document

# Використовуємо спільний засіб виявлення візуальних об’єктів із основного аналізатора.
from visual_review import collect_visual_items
from pptx import Presentation

from docx_page_counter import count_document_extent
from tz_checks import count_extent as fallback_count_extent

MAX_FILES = 120
MAX_FILE_BYTES = 15 * 1024 * 1024
MAX_ARCHIVE_BYTES = 110 * 1024 * 1024
MIN_SLIDES = 10
MIN_WORKSHEET_PAGES = 1

CRITERIA = {
    'teacher': [
        'Мета', 'Очікувані результати', 'Теоретичне ядро',
        'Покроковий дизайн уроку', 'Рекомендовані джерела та ресурси',
        'Методичні акценти', 'Система оцінювання', 'Диференціація',
        'Рефлексія', 'Додатки', 'Методичне забезпечення роботи вчителя',
    ],
    'worksheet': [
        'Типи завдань', 'Рівні складності', 'Поля для відповідей',
        'Рефлексія', 'Глосарій', 'Самостійна робота учнівства',
    ],
    'presentation': ['Візуалізація ключових моментів', 'Підтримка заняття / відеоуроку'],
}

# Стислі критерії того, що слід довести (не просто знайти назву заголовка).
DEFINITIONS = {
    'Мета': 'Сформульовано мету саме цього уроку.',
    'Очікувані результати': 'Є конкретні очікувані результати навчання.',
    'Теоретичне ядро': 'Подано змістові пояснення ключових понять теми.',
    'Покроковий дизайн уроку': 'Визначено послідовність етапів і дій уроку.',
    'Рекомендовані джерела та ресурси': 'Наведено конкретні джерела, посилання або ресурси, а не лише слово «ресурси».',
    'Методичні акценти': 'Є конкретні рекомендації вчителеві щодо проведення уроку.',
    'Система оцінювання': 'Описано спосіб, інструмент або критерій оцінювання навчальних результатів.',
    'Диференціація': 'Передбачено адаптацію діяльності до різних потреб або рівнів учнів.',
    'Рефлексія': 'Є конкретна рефлексійна дія, запитання або завдання.',
    'Додатки': 'Наявні матеріали-додатки: ключі, додаткові тексти, посилання на інтерактиви тощо.',
    'Методичне забезпечення роботи вчителя': 'Матеріал містить практичні інструкції для проведення уроку.',
    'Типи завдань': 'Представлено принаймні два різні типи навчальних завдань; процитувати приклади кожного.',
    'Рівні складності': 'Представлено завдання принаймні двох рівнів складності; процитувати приклади.',
    'Поля для відповідей': 'Є місця або вказівки для фіксації відповідей учнями.',
    'Глосарій': 'Є терміни разом з їхніми поясненнями, а не лише заголовок «Глосарій».',
    'Самостійна робота учнівства': 'Завдання сформульовані для самостійної діяльності учня/учениці.',
    'Візуалізація ключових моментів': 'Візуальні об’єкти пов’язані з ключовими змістовими моментами уроку.',
    'Підтримка заняття / відеоуроку': 'Є послідовність і зміст слайдів, придатна для синхронного заняття або відеоуроку.',
}


def _component(name: str):
    n = PurePosixPath(name.replace('\\', '/')).name.lower().replace('_', ' ').replace('-', ' ')
    if any(v in n for v in ('робочий зошит', 'робочий аркуш', 'worksheet')):
        return 'worksheet'
    if any(v in n for v in ('посібник учителя', 'посібник вчителя', 'учительський посібник',
                            'конспект', 'teacher guide', 'методичний посібник')):
        return 'teacher'
    if n.endswith('.pptx') or any(v in n for v in ('презентац', 'presentation', 'слайди')):
        return 'presentation'
    return None


def _lesson(path: str):
    pieces = path.replace('\\', '/').split('/')
    # Шукаємо номер від найближчої батьківської папки до найвіддаленішої,
    # після цього — в назві файлу. Не вгадуємо за довільними числами всередині назви.
    for part in list(reversed(pieces[:-1])) + [pieces[-1]]:
        m = re.match(r'(?i)^\s*(?:урок\s*[_ .-]*)?(\d{1,3})(?=[_ .-]|$)', part)
        if m and int(m.group(1)) >= 1:
            return int(m.group(1))
    return None


def _files(source: str, uploads):
    entries, problems = [], []
    if source == 'ZIP-архів':
        if not uploads:
            return [], []
        content = uploads.getvalue()
        if len(content) > MAX_ARCHIVE_BYTES:
            return [], ['ZIP перевищує 110 МБ. Розділіть архів на частини.']
        try:
            with ZipFile(io.BytesIO(content)) as archive:
                members = [i for i in archive.infolist() if not i.is_dir()]
                if len(members) > 500:
                    return [], ['У ZIP понад 500 об’єктів. Розділіть архів.']
                for item in members:
                    name = item.filename.replace('\\', '/')
                    parts = name.split('/')
                    if (name.startswith('/') or '..' in parts or
                            any(x.startswith('._') or x == '__MACOSX' for x in parts)):
                        continue
                    if not name.lower().endswith(('.docx', '.pptx', '.pdf')):
                        continue
                    if item.file_size > MAX_FILE_BYTES or item.file_size <= 0:
                        problems.append(f'{name}: розмір файлу некоректний або понад 15 МБ')
                        continue
                    if item.file_size > 1000 * max(item.compress_size, 1):
                        problems.append(f'{name}: аномальний коефіцієнт стиснення — пропущено')
                        continue
                    if len(entries) >= MAX_FILES:
                        problems.append('Ліміт: до 120 документів за пакет.')
                        break
                    entries.append((name, archive.read(item)))
        except (BadZipFile, RuntimeError, ValueError) as exc:
            problems.append(f'Не вдалося прочитати ZIP: {exc}')
    else:
        for f in (uploads or []):
            if len(entries) >= MAX_FILES:
                problems.append('Ліміт: до 120 документів за пакет.')
                break
            if f.size > MAX_FILE_BYTES:
                problems.append(f'{f.name}: понад 15 МБ')
                continue
            entries.append((f.name, f.getvalue()))
    return entries, problems


def _ratio_ok(width, height):
    return bool(height) and abs(float(width) / float(height) - 16 / 9) <= .025


def _pdf_slide_count(raw: bytes):
    """Безпечно: 16:9 сторінки — кандидат на окремий слайд, не доказ.

    Якщо є макет роздатку або неоднозначність, не робимо остаточний висновок.
    """
    with pymupdf.open(stream=raw, filetype='pdf') as pdf:
        pages = len(pdf)
        good = sum(_ratio_ok(p.rect.width, p.rect.height) for p in pdf)
        if pages and good == pages:
            # Макет 16:9 — типовий експорт PPTX, але можливий складний макет.
            return pages, f'{pages} сторінок 16:9; припущення: 1 слайд/сторінку', 'Умовно'
        return None, f'{pages} сторінок PDF, із них {good} у форматі 16:9', 'Макет не підтверджено'


def _text_docx(doc):
    lines = [p.text for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            lines.extend(cell.text for cell in row.cells)
    return '\n'.join(lines)


def _run_size(run, paragraph, doc):
    for size in (run.font.size,
                 run.style.font.size if run.style else None,
                 paragraph.style.font.size if paragraph.style else None,
                 doc.styles['Normal'].font.size if 'Normal' in doc.styles else None):
        if size is not None:
            return float(size.pt)
    return None


def _font_check(doc):
    """Основний текст 14 пт; текст таблиць 12 або 14 пт за погодженим правилом.
    Відхилення в оформленні таблиць не записуємо як помилку основного тексту.
    """
    bad, inspected, unknown = 0, 0, 0
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            if not run.text.strip():
                continue
            pt = _run_size(run, paragraph, doc)
            if pt is None:
                unknown += 1
            else:
                inspected += 1
                if abs(pt - 14) > .1:
                    bad += 1
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        if not run.text.strip():
                            continue
                        pt = _run_size(run, paragraph, doc)
                        if pt is None:
                            unknown += 1
                        else:
                            inspected += 1
                            if not (abs(pt - 12) <= .1 or abs(pt - 14) <= .1):
                                bad += 1
    if bad:
        return f'Ні ({bad} відхил.)'
    if unknown or not inspected:
        return f'? ({unknown} не визначено)'
    return 'Так'


def _extract(filename, raw, component):
    ext = PurePosixPath(filename).suffix.lower()
    data = {'format': ext[1:].upper(), 'text': '', 'pages': None,
            'slides': None, 'ratio': '?', 'font': '—', 'pdf_confidence': None}
    if ext == '.docx':
        doc = Document(io.BytesIO(raw))
        data['text'] = _text_docx(doc)
        data['font'] = _font_check(doc)
        extinfo = count_document_extent(filename, raw, fallback_count_extent)
        data['pages'] = extinfo.get('count')
        if data['pages'] is not None:
            data['pages'] = int(data['pages'])
    elif ext == '.pdf':
        with pymupdf.open(stream=raw, filetype='pdf') as pdf:
            data['pages'] = len(pdf)
            data['text'] = '\n'.join(page.get_text('text') for page in pdf)
        if component == 'presentation':
            n, info, conf = _pdf_slide_count(raw)
            data.update(slides=n, ratio='16:9 (усі)' if n is not None else '?',
                        pdf_confidence=conf, pdf_info=info)
    elif ext == '.pptx':
        prs = Presentation(io.BytesIO(raw))
        data['slides'] = len(prs.slides)
        data['ratio'] = 'Так' if _ratio_ok(prs.slide_width, prs.slide_height) else 'Ні'
        data['text'] = '\n'.join(shape.text for s in prs.slides for shape in s.shapes
                                 if getattr(shape, 'has_text_frame', False))
    return data


def _parse_gemini_response(response):
    candidates = response.get('candidates') or []
    if not candidates:
        raise RuntimeError('Gemini не повернув відповідь.')
    chunks = candidates[0].get('content', {}).get('parts', [])
    content = '\n'.join(part.get('text', '') for part in chunks if isinstance(part, dict))
    try:
        return json.loads(content)
    except (json.JSONDecodeError, TypeError) as exc:
        raise RuntimeError('Gemini повернув некоректний JSON; оцінки відхилено.') from exc


def _check_evidence(fulltext, quote):
    # Допускаємо різницю пробілів, але не довільні перекази моделі.
    norm = lambda x: re.sub(r'\s+', ' ', str(x or '')).strip().casefold()
    q = norm(quote)
    return len(q) >= 12 and q in norm(fulltext)


def _gemini_evaluate(text, component, api_key, model):
    """Жорсткий контракт: лише буквальні цитати з вхідного документа.

    Кожен критерій має хоча б 1 доказовий фрагмент; багатотипність/рівні — 2.
    Непідтверджений результат НЕ перетворюється на «Так».
    """
    names = CRITERIA[component]
    # Не надсилаємо весь пакет одним запитом, щоб не змішувати уроки.
    question = [dict(criterion=x, meaning=DEFINITIONS[x]) for x in names]
    prompt = (
        'Перевір ЛИШЕ наявність змістових елементів згідно з визначенням. '
        'ЖОДНИХ припущень, додавання фактів або переказу замість цитат. '
        'Для кожного критерію поверни item з полями criterion, present (boolean), '
        'evidence (масив буквальних цитат підряд із тексту нижче). '
        'Якщо не можеш підтвердити критерію дослівними цитатами, present=false і evidence=[]. '
        'Для «Типи завдань» і «Рівні складності» надай не менше ДВОХ різних прикладів. '
        'Заголовок сам по собі не є доказом реалізації змісту. '
        'Не додавай інших критеріїв. Поверни тільки JSON об’єкт {"items":[...]}.'
        '\nКРИТЕРІЇ:\n' + json.dumps(question, ensure_ascii=False) +
        '\nТЕКСТ ДОКУМЕНТА:\n' + text[:70000]
    )
    body = {
        'contents': [{'role': 'user', 'parts': [{'text': prompt}]}],
        'generationConfig': {'temperature': 0, 'responseMimeType': 'application/json'},
    }
    url = f'https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent'
    with httpx.Client(timeout=90.0) as client:
        res = client.post(url, params={'key': api_key}, json=body)
    if res.status_code >= 400:
        raise RuntimeError(f'Gemini HTTP {res.status_code}; перевірка змісту не завершена.')
    parsed = _parse_gemini_response(res.json())
    incoming = parsed.get('items') if isinstance(parsed, dict) else None
    if not isinstance(incoming, list):
        raise RuntimeError('Gemini повернув неочікувану структуру; результат відхилено.')
    result = {name: '?' for name in names}
    for item in incoming:
        if not isinstance(item, dict):
            continue
        name = item.get('criterion')
        if name not in result or item.get('present') is not True:
            continue
        evidence = item.get('evidence')
        if not isinstance(evidence, list):
            continue
        min_examples = 2 if name in ('Типи завдань', 'Рівні складності') else 1
        quotes = [x for x in evidence if isinstance(x, str) and _check_evidence(text, x)]
        if len(set(quotes)) >= min_examples:
            result[name] = 'Так*'
    return result




def _slide_pdf(raw, name):
    """Отримати PDF слайдів: для PDF — як є, для PPTX — через LibreOffice.

    Не підмінюємо конвертацію відображенням лише тексту слайда.
    """
    if name.lower().endswith('.pdf'):
        return raw
    if not name.lower().endswith('.pptx'):
        raise ValueError('Для візуальної перевірки потрібен PPTX або PDF.')
    with tempfile.TemporaryDirectory(prefix='tot_slides_') as tmp:
        input_file = os.path.join(tmp, 'presentation.pptx')
        output_dir = os.path.join(tmp, 'converted')
        os.mkdir(output_dir)
        with open(input_file, 'wb') as file:
            file.write(raw)
        result = subprocess.run(
            ['libreoffice', '-env:UserInstallation=file://' + os.path.join(tmp, 'lo_profile'),
             '--headless', '--convert-to', 'pdf', '--outdir', output_dir, input_file],
            capture_output=True, text=True, timeout=90, check=False,
        )
        outfile = os.path.join(output_dir, 'presentation.pdf')
        if result.returncode != 0 or not os.path.isfile(outfile):
            raise RuntimeError('Не вдалося візуалізувати PPTX через LibreOffice.')
        with open(outfile, 'rb') as file:
            return file.read()


def _gemini_json(parts, api_key, model):
    body = {
        'contents': [{'role': 'user', 'parts': parts}],
        'generationConfig': {'temperature': 0, 'responseMimeType': 'application/json'},
    }
    url = f'https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent'
    with httpx.Client(timeout=120.0) as client:
        response = client.post(url, params={'key': api_key}, json=body)
    if response.status_code >= 400:
        raise RuntimeError(f'Gemini HTTP {response.status_code}; візуальна перевірка не виконана.')
    return _parse_gemini_response(response.json())


def _teacher_key_points(text, api_key, model):
    """Ключові навчальні моменти — тільки з буквальними доказами конспекту."""
    if not text.strip():
        return []
    prompt = (
        'Знайди до 8 конкретних ключових змістових моментів ЦЬОГО уроку, '
        'які можна співвіднести із презентацією. Не вигадуй тем чи результатів. '
        'Для кожного поверни label (до 90 символів) та quote — дослівний '
        'фрагмент з конспекту довжиною щонайменше 12 символів, що доводить label. '
        'Не додавати моментів без дослівного доказу. '
        'JSON: {"points":[{"label":"...","quote":"..."}]}\nКОНСПЕКТ:\n'
        + text[:60000]
    )
    data = _gemini_json([{'text': prompt}], api_key, model)
    candidates = data.get('points', []) if isinstance(data, dict) else []
    points = []
    for point in candidates[:8]:
        if not isinstance(point, dict):
            continue
        quote = str(point.get('quote', ''))
        label = str(point.get('label', '')).strip()[:90]
        if label and _check_evidence(text, quote) and label not in [x['label'] for x in points]:
            points.append({'label': label, 'quote': quote})
    return points


def _render_slide_batches(raw_pdf, batch_size=6):
    with pymupdf.open(stream=raw_pdf, filetype='pdf') as pdf:
        batches = []
        for start in range(0, len(pdf), batch_size):
            batch = []
            for index in range(start, min(start + batch_size, len(pdf))):
                # Рендер усієї сторінки: схема, карта, таблиця, графік і текст —
                # всі допустимі способи візуалізації; картинки не обов'язкові.
                pix = pdf[index].get_pixmap(matrix=pymupdf.Matrix(1.25, 1.25), alpha=False)
                batch.append((index + 1, pix.tobytes('jpeg', jpg_quality=78)))
            batches.append(batch)
    return batches


def _verify_visuals(filename, raw, teacher_text, subject, grade, api_key, model):
    """Перевірка всієї презентації за конспектом, без штрафу за текстові слайди.

    Підтвердження є попередньою експертною ознакою, не автоматичним рішенням.
    Відсутність картинок не означає порушення.
    """
    if not teacher_text.strip():
        return '?', '?', ['Конспект відсутній або не містить тексту: зіставлення не виконано.']
    points = _teacher_key_points(teacher_text, api_key, model)
    if not points:
        return '?', '?', ['Неможливо підтвердити ключові моменти дослівними фрагментами конспекту.']

    # Спільна функція основного аналізатора: використовуємо для первинного
    # визначення візуального вмісту. Для оцінки показуємо Gemini ПОВНІ слайди.
    shared_notes = []
    try:
        buffer = io.BytesIO(raw)
        buffer.name = filename
        found, _ = collect_visual_items(buffer)
        shared_notes.append(f'Спільний модуль визначив візуальних об’єктів: {len(found)}.')
    except Exception:
        shared_notes.append('Спільний модуль не повернув об’єкти; повні слайди аналізуються окремо.')
    pdf_raw = _slide_pdf(raw, filename)
    batches = _render_slide_batches(pdf_raw)
    observed = []
    items = [{'point_id': i + 1, 'label': p['label']} for i, p in enumerate(points)]
    for batch in batches:
        permitted = [n for n, _ in batch]
        prompt = (
            'Ти перевіряєш ПОВНІ ЗОБРАЖЕННЯ СЛАЙДІВ НАВЧАЛЬНОЇ ПРЕЗЕНТАЦІЇ. '
            'Кожне зображення позначено номером перед ним. '
            'НЕ вимагай зображення на кожному слайді: схеми, таблиці, карти, '
            'діаграми, формули, часові шкали та логічно структурований текст '
            'можуть бути належною візуалізацією. '
            'Перевір ТІЛЬКИ реально видимий зміст. '
            'Для підтвердженого зв’язку з конспектом поверни point_id (з переліку), '
            'slide (номер одного з переданих слайдів), '
            'evidence (до 160 символів: конкретний видимий об’єкт або точний текст), '
            'kind (схема/таблиця/карта/графік/зображення/структурований текст/інше). '
            'Якщо не можеш указати конкретне — не додавай зв’язок. '
            'Також постав supports_lesson=true, лише якщо на переданих слайдах '
            'є зміст або послідовність, придатні для пояснення теми у занятті; '
            'це НЕ вимагає анімації чи відео. '
            'Поверни JSON {"links":[{"point_id":1,"slide":1,"evidence":"...","kind":"..."}],'
            '"supports_lesson":true}. Не вигадуй іншого. '
            'КЛЮЧОВІ МОМЕНТИ КОНСПЕКТУ: ' + json.dumps(items, ensure_ascii=False)
        )
        parts = [{'text': prompt}]
        for index, jpg in batch:
            parts.append({'text': f'СЛАЙД {index}'})
            parts.append({'inline_data': {'mime_type': 'image/jpeg', 'data': base64.b64encode(jpg).decode('ascii')}})
        response = _gemini_json(parts, api_key, model)
        if not isinstance(response, dict):
            raise RuntimeError('Некоректний JSON візуальної перевірки.')
        valid = []
        for link in response.get('links', []):
            if not isinstance(link, dict):
                continue
            i, slide = link.get('point_id'), link.get('slide')
            evidence = str(link.get('evidence', '')).strip()
            if isinstance(i, int) and 1 <= i <= len(points) and isinstance(slide, int) and slide in permitted and len(evidence) >= 8:
                valid.append((i, slide, evidence[:160], str(link.get('kind', ''))))
        observed.append({'links': valid, 'supports': response.get('supports_lesson') is True})

    covered = {k for chunk in observed for k, _, _, _ in chunk['links']}
    # Це позитивний доказ лише на рівні висновку моделі, не остаточне підтвердження.
    visual_status = f'Ознаки {len(covered)}/{len(points)}*' if covered else '?'
    lesson_status = 'Ознаки є*' if any(v['supports'] for v in observed) else '?'
    evidence_notes = [f'Ключові моменти: {len(covered)}/{len(points)} з попередніми візуальними доказами.']
    for chunk in observed:
        for key, slide, evidence, kind in chunk['links']:
            evidence_notes.append(f'Слайд {slide} · {points[key-1]["label"]} · {kind}: {evidence}')
    evidence_notes.extend(shared_notes)
    if not covered:
        evidence_notes.append('Підтверджених зіставлень немає; це НЕ доказ відсутності візуалізації.')
    return visual_status, lesson_status, evidence_notes


@st.cache_data(show_spinner=False, max_entries=120)
def _cached_visual(filename, raw, teacher_text, subject, grade, api_key, model):
    return _verify_visuals(filename, raw, teacher_text, subject, grade, api_key, model)

@st.cache_data(show_spinner=False, max_entries=500)
def _cached_extract(name, raw, component):
    return _extract(name, raw, component)


@st.cache_data(show_spinner=False, max_entries=500)
def _cached_ai(text, component, api_key, model):
    return _gemini_evaluate(text, component, api_key, model)


def _base_row(subject, grade, lesson):
    return {'Предмет': subject, 'Клас': grade, 'Урок': lesson}


def _apply_result(row, component, actual, content):
    if component == 'teacher':
        row['Формат'] = 'Так' if actual['format'] == 'DOCX' else 'Ні'
        row['Шрифт 14 пт'] = actual['font'] if actual['format'] == 'DOCX' else '?'
        for k in CRITERIA['teacher']:
            row[k] = content.get(k, '?')
    elif component == 'worksheet':
        row['Формат'] = 'Так' if actual['format'] == 'DOCX' else 'Ні'
        pages = actual['pages']
        row['Обсяг'] = f'{pages} стор. ✓' if pages is not None and pages >= MIN_WORKSHEET_PAGES else (
            f'{pages} стор. (−{MIN_WORKSHEET_PAGES - pages})' if pages is not None else '?')
        row['Шрифт 14 пт'] = actual['font'] if actual['format'] == 'DOCX' else '?'
        for original, short in [('Типи завдань', 'Типи завдань'), ('Рівні складності', 'Рівні складності'),
                                ('Поля для відповідей', 'Поля відповідей'), ('Рефлексія', 'Рефлексія'),
                                ('Глосарій', 'Глосарій'), ('Самостійна робота учнівства', 'Призначення')]:
            row[short] = content.get(original, '?')
    else:
        row['Формат'] = 'Так' if actual['format'] in ('PDF', 'PPTX') else 'Ні'
        slides = actual['slides']
        if slides is None:
            row['Слайди (мін. 10)'] = '? (макет PDF)'
        elif slides >= MIN_SLIDES:
            row['Слайди (мін. 10)'] = f'{slides} ✓' + ('*' if actual['format'] == 'PDF' else '')
        else:
            row['Слайди (мін. 10)'] = f'{slides} (−{MIN_SLIDES - slides})' + ('*' if actual['format'] == 'PDF' else '')
        row['16:9'] = actual['ratio']
        # Лише текст слайдів не підтверджує зміст ілюстрацій.
        # До окремої візуальної перевірки зберігаємо невизначений статус.
        row['Візуалізація ключових моментів'] = '? (потрібен аналіз слайдів)'
        row['Підтримка заняття / відеоуроку'] = content.get('Підтримка заняття / відеоуроку', '?')


def _fmt_color(v):
    s = str(v)
    if s == 'Ні' or re.search(r'\(−\d+\)', s) or 'відхил.' in s:
        return 'background-color:#efb2b2;color:#222'
    if s == '?' or s.startswith('?') or s.endswith('*') or s == '—':
        return 'background-color:#fff0cb;color:#222'
    if s == 'Так' or '✓' in s:
        return 'background-color:#b9d9af;color:#222'
    return ''


def _xlsx_bytes(tables, notes):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        for sheet, rows in tables.items():
            df = pd.DataFrame(rows)
            df.to_excel(writer, sheet_name=sheet, index=False)
            ws = writer.sheets[sheet]
            ws.freeze_panes = 'D2'
            ws.auto_filter.ref = ws.dimensions
            from openpyxl.styles import PatternFill, Font, Alignment
            for cell in ws[1]:
                cell.font = Font(bold=True)
                cell.fill = PatternFill('solid', fgColor='DCE6F1')
            for col in ws.columns:
                letter = col[0].column_letter
                ws.column_dimensions[letter].width = min(42, max(13, max(len(str(c.value or '')) for c in col[:60]) + 2))
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    s = str(cell.value or '')
                    if s == 'Ні' or re.search(r'\(−\d+\)', s) or 'відхил.' in s:
                        cell.fill = PatternFill('solid', fgColor='F2A6A6')
                    elif s.startswith('?') or s.endswith('*') or s == '—':
                        cell.fill = PatternFill('solid', fgColor='FFF1C8')
                    elif s == 'Так' or '✓' in s:
                        cell.fill = PatternFill('solid', fgColor='B7D9AE')
                    cell.alignment = Alignment(vertical='center', wrap_text=True)
        pd.DataFrame({'Примітки': notes or ['Немає']}).to_excel(writer, sheet_name='Примітки', index=False)
    return output.getvalue()


def render_tot_tz_review():
    st.title('Перевірка ТЗ для ТОТ')
    st.caption('Пункт 3.2 · завантаження папками або ZIP · три таблиці · один рядок на урок')
    st.warning('Для змістової перевірки текст файлів передається до Gemini API. Не завантажуйте матеріали без дозволу на таке передавання.')
    subject = st.text_input('Навчальний предмет', key='tot_subject')
    grade = st.selectbox('Клас', list(range(5, 13)), key='tot_grade')
    mode = st.radio('Завантаження матеріалів', ['Папка', 'ZIP-архів'], horizontal=True, key='tot_source')
    if mode == 'Папка':
        uploads = st.file_uploader('Вибери папку з підпапками «Урок 1», «Урок 2»…',
                                   type=['docx', 'pdf', 'pptx'],
                                   accept_multiple_files='directory', key='tot_folder')
    else:
        uploads = st.file_uploader('Вибери ZIP із підпапками «Урок 1», «Урок 2»…',
                                   type=['zip'], key='tot_zip')
    files, issues = _files(mode, uploads)
    recognized, problems = [], list(issues)
    for filename, raw in files:
        lesson = _lesson(filename)
        component = _component(filename)
        if lesson is None or component is None:
            problems.append(f'{filename}: не встановлено номер уроку або компонент; пропущено')
            continue
        recognized.append((filename, raw, lesson, component))
    st.caption(f'Знайдено файлів: {len(files)}; розпізнано: {len(recognized)}; зауважень: {len(problems)}')
    for note in problems[:15]:
        st.warning(note)

    ai_key = st.secrets.get('GEMINI_API_KEY', '')
    ai_model = st.secrets.get('GEMINI_MODEL', 'gemini-3.1-flash-lite')
    st.caption('Змістові критерії перевіряє Gemini лише за дослівними доказами з файлу. '
               'Збіг без доказу не зараховується; модель не вирішує питання автоматичного допуску.')
    if st.button('Перевірити весь пакет', type='primary', disabled=not recognized or not subject.strip(),
                 key='tot_run_bulk'):
        # Перший етап: фактичні параметри кожного файлу, включно з PDF-копіями.
        grouped = defaultdict(lambda: defaultdict(list))
        notes = list(problems)
        progress = st.progress(0)
        for i, (name, raw, lesson, component) in enumerate(recognized, 1):
            try:
                parsed = _cached_extract(name, raw, component)
                grouped[lesson][component].append((name, parsed, raw))
            except Exception as exc:
                notes.append(f'{name}: не вдалося перевірити файл — {type(exc).__name__}: {exc}')
            progress.progress(i / len(recognized), text=f'Опрацьовано {i}/{len(recognized)} файлів')
        # Вибираємо для кожного компонента оригінал DOCX/PPTX, а PDF як резерв.
        tables = {'Конспект': [], 'Робочий аркуш': [], 'Презентація': []}
        for lesson in sorted(grouped):
            for comp, title in [('teacher', 'Конспект'), ('worksheet', 'Робочий аркуш'),
                                ('presentation', 'Презентація')]:
                row = _base_row(subject.strip(), grade, lesson)
                options = grouped[lesson].get(comp, [])
                if not options:
                    row['Формат'] = 'Немає'
                    tables[title].append(row)
                    continue
                favorite = '.pptx' if comp == 'presentation' else '.docx'
                name, selected, selected_raw = next(((n, r, b) for n, r, b in options if n.lower().endswith(favorite)), options[0])
                row['Файл'] = PurePosixPath(name).name
                content = {key: '?' for key in CRITERIA[comp]}
                if ai_key and selected['text'].strip():
                    try:
                        content = _cached_ai(selected['text'], comp, ai_key, ai_model)
                    except Exception as exc:
                        notes.append(f'{name}: змістова перевірка Gemini не виконана: {exc}')
                elif not ai_key:
                    notes.append('GEMINI_API_KEY не налаштовано: зміст позначено «?».')
                else:
                    notes.append(f'{name}: немає тексту для доказової перевірки змісту.')
                _apply_result(row, comp, selected, content)
                if comp == 'presentation':
                    teacher_options = grouped[lesson].get('teacher', [])
                    teacher_text = ''
                    if teacher_options:
                        chosen = next(((n, r, b) for n, r, b in teacher_options
                                       if n.lower().endswith('.docx')), teacher_options[0])
                        teacher_text = chosen[1].get('text', '')
                    if ai_key and teacher_text:
                        try:
                            visual, purpose, evidence = _cached_visual(
                                name, selected_raw, teacher_text, subject.strip(),
                                grade, ai_key, ai_model,
                            )
                            row['Візуалізація ключових моментів'] = visual
                            row['Підтримка заняття / відеоуроку'] = purpose
                            notes.extend(f'Урок {lesson} · {name}: {line}' for line in evidence)
                        except Exception as exc:
                            row['Візуалізація ключових моментів'] = '?'
                            row['Підтримка заняття / відеоуроку'] = '?'
                            notes.append(f'Урок {lesson} · {name}: візуальну перевірку не завершено: {type(exc).__name__}: {exc}')
                    else:
                        notes.append(f'Урок {lesson}: немає текстового конспекту або Gemini; зіставлення не виконано.')
                tables[title].append(row)
        progress.empty()
        st.session_state['tot_bulk_result'] = (tables, notes)
    saved = st.session_state.get('tot_bulk_result')
    if not saved:
        return
    tables, notes = saved
    st.caption('Позначення: Так — перевірено; Ні — порушення; ? — не підтверджено; '
               'Так* — ШІ знайшов дослівні докази, потрібне рішення фахівця. '
               'Візуальні ознаки* — попередньо знайдено зв’язок між слайдом і конспектом; відсутність картинки не є порушенням. '
               'PDF зі сторінками 16:9: кількість слайдів умовна, позначена *.')
    for name, rows in tables.items():
        st.subheader(name)
        if rows:
            df = pd.DataFrame(rows)
            st.dataframe(df.style.map(_fmt_color), hide_index=True, use_container_width=True,
                         height=min(510, 90 + 37 * len(df)))
    st.download_button('Завантажити три таблиці Excel',
                       data=_xlsx_bytes(tables, notes), file_name='perevirka_TZ_TOT.xlsx',
                       mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                       key='tot_download_xlsx')
    with st.expander(f'Технічні примітки ({len(notes)})'):
        for message in dict.fromkeys(notes):
            st.write(message)
