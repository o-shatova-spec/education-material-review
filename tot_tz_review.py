"""Перевірка ТЗ для ТОТ (п. 3.2): пакет папок/ZIP, три таблиці.

Кількісні та форматні перевірки: локальний код.
Змістові перевірки: Gemini із перевірюваними буквальними доказами.
Google Sheets не змінюється; контрольні точки результатів зберігаються в Google Drive.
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
from google.oauth2.credentials import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload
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
CHECKPOINT_VERSION = 3
LESSONS_PER_CLICK = 1000  # Усі уроки за запуск; контрольні точки після компонентів
BACKUP_MODEL_DEFAULT = 'gemini-3.5-flash-lite'
THIRD_MODEL_DEFAULT = 'gemini-3.8-flash'  # тільки для зображень/як резерв
GEMMA_TEXT_MODELS = ('gemma-4-26b-a4b-it', 'gemma-4-31b-it')
# Gemma 4 supports image inputs in its model specification. API availability is checked per call.
TEXT_CHUNK_CHARS = 3000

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


def _style_size(style):
    """Resolve a font size along the Word basedOn style hierarchy."""
    visited = set()
    while style is not None and style.style_id not in visited:
        visited.add(style.style_id)
        size = style.font.size
        if size is not None:
            return float(size.pt)
        style = style.base_style
    return None


def _default_font_size(doc):
    """Read explicit font size in DOCX styles.xml docDefaults, if available."""
    try:
        from docx.oxml.ns import qn
        root = doc.styles.element
        defaults = root.find(qn('w:docDefaults'))
        if defaults is None:
            return None
        rpr_default = defaults.find(qn('w:rPrDefault'))
        if rpr_default is None:
            return None
        rpr = rpr_default.find(qn('w:rPr'))
        if rpr is None:
            return None
        size = rpr.find(qn('w:sz'))
        if size is None:
            return None
        raw = size.get(qn('w:val'))
        return float(raw) / 2 if raw is not None else None
    except (TypeError, ValueError, AttributeError):
        return None


def _run_size(run, paragraph, doc, default_size=None):
    # Format resolution order: direct run formatting, character style,
    # paragraph style (incl. basedOn), document defaults.
    if run.font.size is not None:
        return float(run.font.size.pt)
    if run.style is not None:
        size = _style_size(run.style)
        if size is not None:
            return size
    if paragraph.style is not None:
        size = _style_size(paragraph.style)
        if size is not None:
            return size
    return default_size if default_size is not None else _default_font_size(doc)


def _font_check(doc):
    """14 pt in >=50% of main text (weighted by meaningful characters).

    Tables are excluded. Unresolved formatting is neither deemed 14pt nor
    labeled an error; only demonstrable failure gets a negative mark.
    """
    import re
    total = matching = unknown = 0
    default_size = _default_font_size(doc)
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            # Ignore punctuation-only lines and spaces; each character of
            # meaningful main prose gets the same weighting.
            n = sum(ch.isalpha() or ch.isdigit() for ch in run.text)
            if not n:
                continue
            total += n
            pt = _run_size(run, paragraph, doc, default_size)
            if pt is None:
                unknown += n
            elif abs(pt - 14) <= 0.1:
                matching += n

    if not total:
        return '— (основного тексту немає)'
    confirmed = matching / total
    maximum_possible = (matching + unknown) / total
    percent = 100 * confirmed
    if confirmed >= .5:
        return f'Так ({percent:.1f}% тексту — 14 пт)'
    if maximum_possible < .5:
        return f'Ні ({percent:.1f}% тексту — 14 пт; норма ≥50%)'
    # Avoid flooding the report with manual-review requests for styles
    # where no actual violation has been established.
    return 'Відхилень не підтверджено (частину шрифту не визначено)'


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


class GeminiOutputError(RuntimeError):
    """Output formatting failure, not a problem with the educational material."""


class GeminiTransientError(RuntimeError):
    """Temporary Gemini/network failure. Leave this component pending for a later run."""


class SlideRenderingError(RuntimeError):
    """Slide conversion failed; do not mark the presentation as compliant or noncompliant."""



def _parse_gemini_response(response):
    candidates = response.get('candidates') or []
    if not candidates:
        raise GeminiOutputError('Gemini не повернув кандидата відповіді.')
    candidate = candidates[0]
    parts = candidate.get('content', {}).get('parts', [])
    content = '\n'.join(str(p.get('text', '')) for p in parts
                         if isinstance(p, dict) and p.get('text'))
    if not content.strip():
        raise GeminiOutputError('Gemini повернув порожню відповідь.')
    clean = content.strip()
    if clean.startswith('```'):
        clean = re.sub(r'^```(?:json)?\s*', '', clean, flags=re.I)
        clean = re.sub(r'\s*```$', '', clean)
    try:
        parsed = json.loads(clean)
    except (json.JSONDecodeError, TypeError) as exc:
        raise GeminiOutputError('Некоректний JSON у відповіді Gemini.') from exc
    if not isinstance(parsed, dict):
        raise GeminiOutputError('Gemini повернув не JSON-об’єкт.')
    return parsed


def _check_evidence(fulltext, quote):
    # Допускаємо різницю пробілів, але не довільні перекази моделі.
    norm = lambda x: re.sub(r'\s+', ' ', str(x or '')).strip().casefold()
    q = norm(quote)
    return len(q) >= 12 and q in norm(fulltext)


def _split_review_text(text, max_chars=TEXT_CHUNK_CHARS):
    """Детерміновані частини без втрати символів, щоб не перевищувати Gemma TPM."""
    if not text:
        return []
    return [text[i:i + max_chars] for i in range(0, len(text), max_chars)]


def _gemini_evaluate(text, component, api_key, model, chunk_state=None, checkpoint=None):
    """Перевірка малими запитами (не більше 3 критеріїв).

    Кожна підтверджена група негайно зберігається; старі завершені
    контрольні точки формату `0`, `1`, ... залишаються сумісними.
    """
    names = CRITERIA[component]
    chunks = _split_review_text(text, max_chars=TEXT_CHUNK_CHARS)
    if not chunks:
        return {name: 'Не підтверджено' for name in names}
    if chunk_state is None:
        chunk_state = {}
    # Запитуємо максимум три критерії: довгі JSON-відповіді free-router
    # часто закінчувалися на finish_reason=length.
    groups = [names[i:i+3] for i in range(0, len(names), 3)]
    for index, chunk in enumerate(chunks):
        digest = hashlib.sha256(chunk.encode('utf-8')).hexdigest()
        legacy = chunk_state.get(str(index))
        if legacy and legacy.get('hash') == digest:
            continue
        for group_index, group in enumerate(groups):
            chunk_key = f'{index}:g{group_index}'
            saved = chunk_state.get(chunk_key)
            if saved and saved.get('hash') == digest:
                continue
            question = [dict(criterion=k, meaning=DEFINITIONS[k]) for k in group]
            prompt = (
                'Проаналізуй фрагмент навчального матеріалу. Перевір лише ТРИ '
                'або менше перелічених критеріїв. Для кожного поверни одну коротку '
                'дослівну цитату, що ПІДТВЕРДЖУЄ відповідність; якщо доказу немає, '
                'present=false та evidence=[]. Для різних типів завдань/складності '
                'можна 2-3 короткі різні цитати. Нічого не вигадуй. '
                'Дай ЛИШЕ компактний JSON виду '
                '{"items":[{"criterion":"точна назва","present":true,'
                '"evidence":["цитата"]}]}. Не переписуй документ. '
                'Це фрагмент, тому відсутність доказу тут не доводить '
                'відсутність у всьому файлі. '
                'КРИТЕРІЇ: ' + json.dumps(question, ensure_ascii=False) +
                '\nФРАГМЕНТ:\n' + chunk
            )
            parsed = _gemini_json([{'text': prompt}], api_key, model, expected='text')
            verified = {}
            for item in parsed.get('items', []):
                if not isinstance(item, dict) or item.get('present') is not True:
                    continue
                name = item.get('criterion')
                if name not in group:
                    continue
                evidence = item.get('evidence') or []
                quotes = [x for x in evidence if isinstance(x, str) and _check_evidence(chunk, x)]
                if quotes:
                    verified[name] = list(dict.fromkeys(quotes))[:4]
            chunk_state[chunk_key] = {
                'quotes': verified,
                'model': st.session_state.get('_tot_last_success_model', model),
                'hash': digest,
            }
            if checkpoint:
                checkpoint()
    all_quotes = {name: set() for name in names}
    for index, chunk in enumerate(chunks):
        digest = hashlib.sha256(chunk.encode('utf-8')).hexdigest()
        legacy = chunk_state.get(str(index))
        if legacy and legacy.get('hash') == digest:
            records = [legacy]
        else:
            records = [chunk_state.get(f'{index}:g{gi}') for gi in range(len(groups))]
            if any(not r or r.get('hash') != digest for r in records):
                raise GeminiOutputError('Частину перевірки збережено; інші групи критеріїв залишаються в черзі.')
        for saved in records:
            for name, quotes in saved.get('quotes', {}).items():
                if name in all_quotes:
                    all_quotes[name].update(x for x in quotes if _check_evidence(text, x))
    return {
        name: ('Так' if len(all_quotes[name]) >=
               (2 if name in ('Типи завдань', 'Рівні складності') else 1)
               else 'Не підтверджено') for name in names
    }

def _slide_pdf(raw, name):
    """PDF повертаємо як є; PPTX перетворюємо з діагностикою LibreOffice."""
    if name.lower().endswith('.pdf'):
        return raw
    if not name.lower().endswith('.pptx'):
        raise SlideRenderingError('Формат не підтримується для візуалізації.')
    with tempfile.TemporaryDirectory(prefix='tot_slides_') as tmp:
        input_file = os.path.join(tmp, 'presentation.pptx')
        output_dir = os.path.join(tmp, 'converted')
        os.mkdir(output_dir)
        with open(input_file, 'wb') as file:
            file.write(raw)
        try:
            result = subprocess.run(
                ['libreoffice', '-env:UserInstallation=file://' + os.path.join(tmp, 'lo_profile'),
                 '--headless', '--convert-to', 'pdf', '--outdir', output_dir, input_file],
                capture_output=True, text=True, timeout=90, check=False,
            )
        except FileNotFoundError as exc:
            raise SlideRenderingError('LibreOffice не встановлено на сервері.') from exc
        except subprocess.TimeoutExpired as exc:
            raise SlideRenderingError('Перетворення PPTX перевищило 90 секунд.') from exc
        outfile = os.path.join(output_dir, 'presentation.pdf')
        if result.returncode != 0 or not os.path.isfile(outfile):
            details = (result.stderr or result.stdout or '').strip().replace('\n', ' ')[:240]
            raise SlideRenderingError(
                'LibreOffice не створив PDF (код ' + str(result.returncode) + '). ' + details
            )
        with open(outfile, 'rb') as file:
            pdf_raw = file.read()
        try:
            with pymupdf.open(stream=pdf_raw, filetype='pdf') as pdf:
                if not len(pdf):
                    raise ValueError('Порожній PDF')
        except Exception as exc:
            raise SlideRenderingError('LibreOffice створив некоректний PDF.') from exc
        return pdf_raw


def _matching_pdf_presentation(options, original_name, pptx_slides):
    """Повертає PDF-версію того ж уроку лише за однозначної структурної відповідності.

    Мінімум: один PDF кандидат, та сама кількість сторінок і формат усіх сторінок 16:9.
    Якщо є декілька PDF, вимагаємо збігу очищених базових назв.
    """
    pdf_options = [(name, data, raw) for name, data, raw in options
                   if name.lower().endswith('.pdf')]
    if not pdf_options or not isinstance(pptx_slides, int):
        return None
    valid = [(name, data, raw) for name, data, raw in pdf_options
             if data.get('pages') == pptx_slides and
             data.get('pdf_confidence') == 'Умовно']
    if len(valid) == 1 and len(pdf_options) == 1:
        return valid[0]
    stem = PurePosixPath(original_name).stem.lower().replace('_', ' ').replace('-', ' ').strip()
    exact = [item for item in valid if
             PurePosixPath(item[0]).stem.lower().replace('_', ' ').replace('-', ' ').strip() == stem]
    return exact[0] if len(exact) == 1 else None




def _external_json_fallback(parts, expected):
    """OpenRouter: спочатку маршрутизатор, потім запасна текстова модель.

    Не вимикаємо reasoning для моделей, де воно обов'язкове.
    Приймаємо лише структуровані відповіді; цитати згодом звіряються
    дослівно з оригінальним документом у _gemini_evaluate.
    """
    st.session_state.pop('_tot_external_last_error', None)
    # OpenRouter free-model daily quota is account-wide, not per model.
    # Once it returns free-models-per-day, stop all calls for this session.
    if st.session_state.get('_tot_openrouter_daily_exhausted'):
        st.session_state['_tot_external_last_error'] = (
            'OpenRouter: денний ліміт безкоштовних запитів вичерпано; ' 
            'повторні виклики цього запуску не виконуються.')
        return None
    enabled = st.secrets.get('OPENROUTER_ENABLED', False)
    if isinstance(enabled, str):
        enabled = enabled.strip().lower() in ('true', '1', 'yes', 'on')
    if not enabled:
        st.session_state['_tot_external_last_error'] = (
            'OpenRouter вимкнено: OPENROUTER_ENABLED має бути true на верхньому рівні Secrets.')
        return None
    api_key = str(st.secrets.get('OPENROUTER_API_KEY', '')).strip()
    if not api_key:
        st.session_state['_tot_external_last_error'] = (
            'Немає OPENROUTER_API_KEY на верхньому рівні Streamlit Secrets.')
        return None

    has_images = any('inline_data' in part for part in parts)
    setting = 'OPENROUTER_VISION_MODEL' if has_images else 'OPENROUTER_TEXT_MODEL'
    model = str(st.secrets.get(setting, 'openrouter/free')).strip() or 'openrouter/free'
    content = []
    for part in parts:
        if 'text' in part:
            content.append({'type': 'text', 'text': str(part['text'])})
        elif 'inline_data' in part:
            img = part['inline_data']
            content.append({'type': 'image_url', 'image_url': {
                'url': 'data:' + str(img.get('mime_type', 'image/jpeg')) + ';base64,' + img['data']}})

    schema_hint = {
        'text': '{"items":[{"criterion":"Назва критерію","present":true,"evidence":["дослівна цитата"]}]}',
        'points': '{"points":[{"label":"назва","quote":"цитата"}]}',
        'visual': '{"links":[{"point_id":1,"slide":1,"evidence":"видимий зміст","kind":"схема"}],"supports_lesson":true}',
    }.get(expected, '{}')
    messages = [
        {'role': 'system', 'content':
            'Перевіряй навчальні матеріали. Поверни ТІЛЬКИ JSON-об’єкт, '
            'без Markdown, без пояснень і вступу. Формат відповіді: ' + schema_hint + '. '
            'Для відсутнього доказу використовуй present=false, evidence=[]. '
            'Не вигадуй і не перефразовуй цитати; не переписуй весь документ.'},
        {'role': 'user', 'content': content},
    ]
    required = {'text': 'items', 'points': 'points', 'visual': 'links'}
    selected = [model]
    if not has_images and model == 'openrouter/free':
        selected.append('recursive/flint-v1.1:free')
    selected = list(dict.fromkeys(selected))
    errors = []

    def parse_json(answer):
        if isinstance(answer, list):
            answer = '\n'.join(x.get('text', '') for x in answer if isinstance(x, dict))
        if not isinstance(answer, str) or not answer.strip():
            return None
        clean = re.sub(r'^```(?:json)?\s*', '', answer.strip(), flags=re.I)
        clean = re.sub(r'\s*```$', '', clean)
        try:
            return json.loads(clean)
        except (json.JSONDecodeError, ValueError):
            first, last = clean.find('{'), clean.rfind('}')
            if first >= 0 and last > first:
                try:
                    return json.loads(clean[first:last + 1])
                except (json.JSONDecodeError, ValueError):
                    pass
            first, last = clean.find('['), clean.rfind(']')
            if first >= 0 and last > first:
                try:
                    return json.loads(clean[first:last + 1])
                except (json.JSONDecodeError, ValueError):
                    pass
        return None

    def normalize(data):
        """Дозволяємо поширені варіанти JSON, без вигадування відсутніх полів."""
        field = required.get(expected)
        if isinstance(data, list):
            data = {field: data}
        if not isinstance(data, dict):
            return None
        if field and not isinstance(data.get(field), list):
            for alternate in ('result', 'results', 'data', 'response', 'criteria', 'checks', 'evaluation'):
                candidate = data.get(alternate)
                if isinstance(candidate, list):
                    data = {**data, field: candidate}
                    break
                if isinstance(candidate, dict) and isinstance(candidate.get(field), list):
                    data = {**data, field: candidate[field]}
                    break
        # Деякі моделі повертають перелік без обгортки items або іншою назвою.
        if expected == 'text' and not isinstance(data.get('items'), list):
            candidate = []
            for criterion, result in data.items():
                if not isinstance(result, dict) or 'evidence' not in result:
                    continue
                evidence = result.get('evidence')
                candidate.append({'criterion': criterion,
                                  'present': result.get('present') is True,
                                  'evidence': evidence if isinstance(evidence, list) else []})
            if candidate:
                data['items'] = candidate
        if field and not isinstance(data.get(field), list):
            return None
        if expected == 'visual' and not isinstance(data.get('supports_lesson'), bool):
            return None
        if expected == 'text':
            entries = []
            for item in data['items']:
                if not isinstance(item, dict):
                    continue
                criterion = item.get('criterion') or item.get('name')
                evidence = item.get('evidence') or item.get('quotes') or []
                if isinstance(evidence, str):
                    evidence = [evidence]
                if criterion and isinstance(evidence, list):
                    entries.append({'criterion': str(criterion),
                                    'present': item.get('present') is True,
                                    'evidence': [q for q in evidence if isinstance(q, str)]})
            if not entries:
                return None
            data['items'] = entries
        return data

    try:
        with httpx.Client(timeout=httpx.Timeout(connect=12, read=90, write=30, pool=10)) as client:
            for candidate in selected:
                if st.session_state.get('_tot_openrouter_daily_exhausted'):
                    break
                flint = candidate.startswith('recursive/flint-')
                request_body = {
                    'model': candidate,
                    'messages': messages,
                    'temperature': 0,
                    'max_tokens': 3200 if flint else (2400 if expected == 'text' else 2000),
                    'response_format': {'type': 'json_object'},
                }
                # Flint requires reasoning. Do NOT include reasoning.enabled=false.
                # For openrouter/free the routed provider may differ: omit this
                # parameter so the router can select its supported defaults.
                if flint:
                    request_body['reasoning'] = {'enabled': True}
                for attempt in range(2):
                    try:
                        response = client.post(
                            'https://openrouter.ai/api/v1/chat/completions',
                            headers={'Authorization': 'Bearer ' + api_key,
                                     'Content-Type': 'application/json',
                                     'HTTP-Referer': 'https://education-material-review.streamlit.app',
                                     'X-Title': 'Education Material Review'},
                            json=request_body)
                    except httpx.HTTPError as exc:
                        errors.append(candidate + ': ' + type(exc).__name__)
                        break
                    if response.status_code >= 400:
                        try:
                            description = str(response.json().get('error', {}).get('message', ''))[:180]
                        except (ValueError, AttributeError, TypeError):
                            description = ''
                        if response.status_code == 400 and attempt == 0:
                            # The free model may reject response_format JSON mode.
                            if 'reasoning' in description.lower() and 'mandatory' in description.lower():
                                request_body['reasoning'] = {'enabled': True}
                                continue
                            if 'response_format' in description.lower() or 'json_object' in description.lower():
                                request_body.pop('response_format', None)
                                continue
                        if response.status_code == 429 and re.search(
                            r'free.models.per.day|requests.per.day|daily.*limit', description, re.I
                        ):
                            st.session_state['_tot_openrouter_daily_exhausted'] = True
                            errors.append('OpenRouter: HTTP 429 — денний ліміт безкоштовних моделей ' 
                                          'вичерпано; нових запитів у цьому запуску не буде.')
                            break
                        errors.append(f'{candidate}: HTTP {response.status_code} {description}')
                        break
                    try:
                        body = response.json()
                    except ValueError:
                        errors.append(candidate + ': відповідь API не є JSON')
                        break
                    choices = body.get('choices') or []
                    if not choices:
                        errors.append(candidate + ': порожній список відповідей')
                        break
                    choice = choices[0]
                    answer = (choice.get('message') or {}).get('content') or ''
                    reason = str(choice.get('finish_reason') or '')
                    served = str(body.get('model') or candidate)
                    data = normalize(parse_json(answer))
                    if data is None:
                        errors.append(f'{served}: некоректна схема JSON або немає списку '
                                      f'{required.get(expected)} (finish_reason={reason})')
                        break
                    st.session_state['_tot_last_success_model'] = 'OpenRouter: ' + served
                    st.session_state['_tot_external_last_status'] = 'success: ' + served
                    st.session_state['_tot_external_last_error'] = ''
                    return data
    except (ValueError, KeyError, TypeError) as exc:
        errors.append('OpenRouter: ' + type(exc).__name__)
    st.session_state['_tot_external_last_error'] = '; '.join(errors)[-550:] or 'OpenRouter не повернув результат.'
    st.session_state['_tot_external_last_status'] = 'failed: ' + str(st.session_state['_tot_external_last_error'])[:180]
    return None

def _gemini_json(parts, api_key, model, expected=None):
    """По одній спробі на модель: основна, резервна і третя.

    Повертаємо лише валідний JSON. Фактична модель фіксується в session_state,
    а викликач зберігає її в контрольній точці разом із результатом.
    """
    response_schema = None
    if expected == 'visual':
        response_schema = {
            'type': 'OBJECT',
            'properties': {
                'links': {'type': 'ARRAY', 'items': {
                    'type': 'OBJECT', 'properties': {
                        'point_id': {'type': 'INTEGER'},
                        'slide': {'type': 'INTEGER'},
                        'evidence': {'type': 'STRING'},
                        'kind': {'type': 'STRING'},
                    }, 'required': ['point_id', 'slide', 'evidence']}},
                'supports_lesson': {'type': 'BOOLEAN'},
            }, 'required': ['links', 'supports_lesson'],
        }
    elif expected == 'points':
        response_schema = {
            'type': 'OBJECT', 'properties': {
                'points': {'type': 'ARRAY', 'items': {
                    'type': 'OBJECT', 'properties': {
                        'label': {'type': 'STRING'}, 'quote': {'type': 'STRING'},
                    }, 'required': ['label', 'quote']}}
            }, 'required': ['points'],
        }
    elif expected == 'text':
        response_schema = {
            'type': 'OBJECT', 'properties': {
                'items': {'type': 'ARRAY', 'items': {
                    'type': 'OBJECT', 'properties': {
                        'criterion': {'type': 'STRING'},
                        'present': {'type': 'BOOLEAN'},
                        'evidence': {'type': 'ARRAY', 'items': {'type': 'STRING'}},
                    }, 'required': ['criterion', 'present', 'evidence']}}
            }, 'required': ['items'],
        }
    config = {'temperature': 0, 'responseMimeType': 'application/json',
              'maxOutputTokens': 1600}
    if response_schema:
        config['responseSchema'] = response_schema
    body = {'contents': [{'role': 'user', 'parts': parts}],
            'generationConfig': config}
    backup = str(st.secrets.get('GEMINI_BACKUP_MODEL', BACKUP_MODEL_DEFAULT)).strip()
    # Навіть якщо старе значення залишилося в Secrets, недоступну модель не викликаємо.
    third = str(st.secrets.get('GEMINI_THIRD_MODEL', THIRD_MODEL_DEFAULT)).strip()
    # Не викликаємо застарілу модель, навіть якщо вона лишилася в Secrets.
    if third in ('gemini-2.5-flash-lite', 'gemini-2.5-flash'):
        third = THIRD_MODEL_DEFAULT
    # Порядок моделей не змінює ключ контрольної точки й критерії ТЗ.
    # Кожен запит надсилаємо щонайбільше раз на модель; успішну відповідь кешуємо.
    # Порядок погоджено: спочатку Gemini, лише потім Gemma для тексту.
    ordered = [model, backup, third]
    # Points are text-only; visual batches have JPEG images. Try Gemma 4 after Gemini for both.
    choices = list(dict.fromkeys(ordered + (list(GEMMA_TEXT_MODELS)
                                          if expected in ('text', 'points', 'visual') else [])))
    now = time.time()
    # Не звертаємося до моделі, яка щойно вичерпала квоту.
    blocked = st.session_state.setdefault('_tot_model_block_until', {})
    vision_unsupported = st.session_state.setdefault('_tot_gemma_vision_unsupported', {})
    tried = []
    timeout = httpx.Timeout(connect=10.0, read=35.0, write=20.0, pool=10.0)
    with httpx.Client(timeout=timeout) as client:
        for candidate_model in (choices if api_key else []):
            if float(blocked.get(candidate_model, 0) or 0) > now:
                tried.append(f'{candidate_model}: тимчасово заблокована після API-помилки')
                continue
            is_gemma = candidate_model.startswith('gemma-4-')
            has_images = any('inline_data' in part for part in parts)
            # A 400 response to an image request must not disable text analysis.
            if is_gemma and has_images and vision_unsupported.get(candidate_model):
                tried.append(f'{candidate_model}: вхідні зображення API не підтримує')
                continue
            candidate_config = dict(config)
            if is_gemma:
                # Для Gemma 4 JSON просимо в тексті. Не передаємо responseSchema,
                # оскільки її підтримка може відрізнятися від Gemini.
                candidate_config = {'temperature': 0, 'maxOutputTokens': 1500}
                # Gemma has 16k input tokens/minute per model on the user's free tier.
                # Slow down image requests and shrink visual payloads.
                last = st.session_state.setdefault('_tot_gemma_last_request', {})
                gap = 25.0 if has_images else 12.0
                remaining = gap - (time.monotonic() - float(last.get(candidate_model, 0)))
                if remaining > 0:
                    time.sleep(remaining)
                last[candidate_model] = time.monotonic()
            candidate_parts = parts
            if is_gemma and has_images:
                # JPEG bytes already come from our own PDF renderer. Reduce resolution
                # so a few slides fit within the smaller Gemma throughput allowance.
                from PIL import Image
                candidate_parts = []
                for part in parts:
                    if 'inline_data' not in part:
                        candidate_parts.append(part)
                        continue
                    try:
                        blob = base64.b64decode(part['inline_data']['data'])
                        with Image.open(io.BytesIO(blob)) as im:
                            im = im.convert('RGB')
                            im.thumbnail((720, 720))
                            out = io.BytesIO()
                            im.save(out, format='JPEG', quality=68, optimize=True)
                            candidate_parts.append({'inline_data': {'mime_type': 'image/jpeg',
                                'data': base64.b64encode(out.getvalue()).decode('ascii')}})
                    except Exception:
                        candidate_parts.append(part)
            candidate_body = {'contents': [{'role': 'user', 'parts': candidate_parts}],
                              'generationConfig': candidate_config}
            url = ('https://generativelanguage.googleapis.com/v1beta/models/'
                   f'{candidate_model}:generateContent')
            try:
                response = client.post(url, params={'key': api_key}, json=candidate_body)
            except (httpx.TimeoutException, httpx.NetworkError, httpx.RemoteProtocolError) as exc:
                blocked[candidate_model] = time.time() + 600
                tried.append(f'{candidate_model}: мережева помилка ({type(exc).__name__})')
                continue
            status = response.status_code
            if status in (429, 500, 502, 503, 504):
                # 429 може бути денним лімітом; не спамимо повторними запитами.
                try:
                    payload_error = response.json().get('error', {})
                    message = str(payload_error.get('message', ''))
                except (ValueError, TypeError, AttributeError):
                    message = ''
                # 429 не завжди означає денну квоту. Не блокуємо модель на
                # 24 години через коротке перевищення RPM або TPM.
                is_daily = bool(re.search(r'per.?day|daily|requests.?per.?day|RPD', message, re.I))
                if status == 429:
                    cooldown = 3600 if is_daily else 90
                else:
                    cooldown = 90
                blocked[candidate_model] = time.time() + cooldown
                tried.append(f'{candidate_model}: HTTP {status}' +
                             (f' ({message[:170]})' if message else ''))
                continue
            if status == 404:
                # Модель недоступна для цього проєкту. Не зупиняємо пакет.
                blocked[candidate_model] = float('inf')
                tried.append(f'{candidate_model}: HTTP 404 — модель недоступна; пропущено')
                continue
            if is_gemma and status in (400, 403):
                if has_images and status == 400:
                    vision_unsupported[candidate_model] = True
                    tried.append(f'{candidate_model}: HTTP 400 — зображення недоступні для цієї моделі/API')
                else:
                    blocked[candidate_model] = time.time() + 3600
                    tried.append(f'{candidate_model}: HTTP {status} — не підтримується поточний запит')
                continue
            if status >= 400:
                try:
                    details = response.json().get('error', {}).get('message', '')
                except (ValueError, TypeError, AttributeError):
                    details = ''
                tried.append(f'{candidate_model}: HTTP {status} — {str(details)[:180]}')
                blocked[candidate_model] = time.time() + (3600 if status in (401, 403) else 120)
                continue
            try:
                obj = _parse_gemini_response(response.json())
            except (GeminiOutputError, ValueError, TypeError):
                tried.append(f'{candidate_model}: некоректний структурований результат')
                continue
            if expected == 'visual' and (not isinstance(obj.get('links'), list)
                    or not isinstance(obj.get('supports_lesson'), bool)):
                tried.append(f'{candidate_model}: некоректна схема visual')
                continue
            if expected == 'points' and not isinstance(obj.get('points'), list):
                tried.append(f'{candidate_model}: некоректна схема points')
                continue
            if expected == 'text' and not isinstance(obj.get('items'), list):
                tried.append(f'{candidate_model}: некоректна схема items')
                continue
            st.session_state['_tot_last_success_model'] = candidate_model
            return obj
    alternative = _external_json_fallback(parts, expected)
    if alternative is not None:
        return alternative
    detail = st.session_state.get('_tot_external_last_error', '')
    if detail:
        tried.append('OpenRouter: ' + str(detail)[:230])
    raise GeminiTransientError(
        'Моделі не повернули валідного структурованого результату; успішні частини збережено. '
        + '; '.join(tried))


def _teacher_key_points(text, api_key, model):
    """Ключові навчальні моменти — тільки з буквальними доказами конспекту."""
    if not text.strip():
        return []
    prompt = (
        'Знайди до 5 конкретних ключових змістових моментів ЦЬОГО уроку, '
        'які можна співвіднести із презентацією. Не вигадуй тем чи результатів. '
        'Для кожного поверни label (до 90 символів) та quote — дослівний '
        'фрагмент з конспекту довжиною щонайменше 12 символів, що доводить label. '
        'Не додавати моментів без дослівного доказу. '
        'JSON: {"points":[{"label":"...","quote":"..."}]}\nКОНСПЕКТ:\n'
        + text[:6500]
    )
    data = _gemini_json([{'text': prompt}], api_key, model, expected='points')
    candidates = data.get('points', []) if isinstance(data, dict) else []
    points = []
    for point in candidates[:5]:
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


def _verify_visuals(filename, raw, teacher_text, subject, grade, api_key, model,
                    state=None, checkpoint=None):
    """Check full slides; persist verified *batch output* after every Gemini call.

    Batch checkpoint is keyed by presentation/teacher hashes and model at caller.
    """
    state = state if state is not None else {}
    if not teacher_text.strip():
        return '?', '?', ['Не знайдено тексту конспекту для порівняння.']
    # Не витрачаємо Gemini на ключові моменти, якщо презентацію не вдалось візуалізувати.
    pdf_raw = _slide_pdf(raw, filename)
    points = state.get('points')
    if points is None or state.get('points_error'):
        try:
            points = _teacher_key_points(teacher_text, api_key, model)
            state.pop('points_error', None)
        except GeminiOutputError as exc:
            state['points_error'] = 'Не вдалося отримати структурований перелік ключових моментів.'
            if checkpoint:
                checkpoint()
            raise GeminiOutputError('Перелік ключових моментів не отримано; презентація залишається у черзі.') from exc
        state['points'] = points
        if points:
            state['points_model'] = st.session_state.get('_tot_last_success_model', model)
        if checkpoint:
            checkpoint()
    if not points:
        return '?', '?', ['Ключові моменти конспекту не підтверджені цитатами.']
    # Two slides per request for a new visual run: safer for Gemma 4's lower TPM.
    # Preserve historical six-slide checkpoints without discarding completed work.
    batches = _render_slide_batches(pdf_raw, batch_size=(6 if state.get('batches') else 1))
    items = [{'point_id': i + 1, 'label': p['label']} for i, p in enumerate(points)]
    batch_results = state.setdefault('batches', {})
    for batch in batches:
        batch_id = str(batch[0][0])
        if batch_id in batch_results and not batch_results[batch_id].get('error'):
            continue
        permitted = [n for n, _ in batch]
        prompt = (
            'Ти перевіряєш ПОВНІ СЛАЙДИ презентації. На кожному зображенні перед ним є номер. '
            'Фотографії не обов’язкові: схеми, таблиці, карти, графіки, хронологія, '
            'формули та структурований текст можуть бути придатними для навчання. '
            'Поверни тільки фактично видимі відповідності ключовим моментам конспекту. '
            'Кожен link: point_id, slide, evidence (конкретний видимий елемент), kind. '
            'Якщо доказу немає, не додавай link. '
            'supports_lesson=true тільки коли є зміст для пояснення теми уроку. '
            'JSON: {"links":[{"point_id":1,"slide":1,"evidence":"...","kind":"..."}],'
            '"supports_lesson":true}. '
            'КЛЮЧОВІ МОМЕНТИ: ' + json.dumps(items, ensure_ascii=False)
        )
        parts = [{'text': prompt}]
        for index, jpg in batch:
            parts.append({'text': f'СЛАЙД {index}'})
            parts.append({'inline_data': {'mime_type': 'image/jpeg',
                        'data': base64.b64encode(jpg).decode('ascii')}})
        try:
            response = _gemini_json(parts, api_key, model, expected='visual')
        except GeminiOutputError as exc:
            # Preserve successful batches; reattempt only this failed batch next time.
            batch_results[batch_id] = {'links': [], 'supports': False,
                                       'error': 'Не отримано структурованої відповіді Gemini'}
            if checkpoint:
                checkpoint()
            raise GeminiOutputError('Неправильна відповідь для пакета слайдів; залишено у черзі.') from exc
        valid = []
        for link in response.get('links', []):
            if not isinstance(link, dict):
                continue
            i, slide = link.get('point_id'), link.get('slide')
            evidence = str(link.get('evidence', '')).strip()
            if isinstance(i, int) and 1 <= i <= len(points) and isinstance(slide, int) \
                    and slide in permitted and len(evidence) >= 8:
                valid.append([i, slide, evidence[:160], str(link.get('kind', ''))])
        batch_results[batch_id] = {'links': valid,
                                   'supports': response.get('supports_lesson') is True,
                                   'model': st.session_state.get('_tot_last_success_model', model)}
        if checkpoint:
            checkpoint()
    covered = {item[0] for result in batch_results.values() for item in result['links']}
    failed_batches = sum(bool(r.get('error')) for r in batch_results.values())
    visual_status = ('Так' if len(covered) == len(points) else 'Частково') if covered else 'Не підтверджено'
    lesson_status = 'Так' if covered and any(r['supports'] for r in batch_results.values()) else 'Не підтверджено'
    if failed_batches:
        visual_status = 'Частково' if covered else 'Не підтверджено'
        lesson_status = 'Частково' if covered else 'Не підтверджено'
    evidence_notes = [f'Ключові моменти: підтверджено {len(covered)} із {len(points)}; недоступні пакети слайдів: {failed_batches}.']
    for result in batch_results.values():
        for key, slide, evidence, kind in result['links']:
            evidence_notes.append(f'Слайд {slide} · {points[key-1]["label"]} · {kind}: {evidence}')
    if not covered:
        evidence_notes.append('Відсутність зіставлень не доводить невідповідність.')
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
    if s == 'Ні' or s.startswith('Ні (') or re.search(r'\(−\d+\)', s) or 'відхил.' in s:
        return 'background-color:#efb2b2;color:#222'
    if s == '?' or s.startswith('?') or s.endswith('*') or s in ('—', 'Частково', 'Не підтверджено'):
        return 'background-color:#fff0cb;color:#222'
    if s == 'Так' or s.startswith('Так (') or '✓' in s:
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
                    if s == 'Ні' or s.startswith('Ні (') or re.search(r'\(−\d+\)', s) or 'відхил.' in s:
                        cell.fill = PatternFill('solid', fgColor='F2A6A6')
                    elif s.startswith('?') or s.endswith('*') or s in ('—', 'Частково', 'Не підтверджено'):
                        cell.fill = PatternFill('solid', fgColor='FFF1C8')
                    elif s == 'Так' or s.startswith('Так (') or '✓' in s:
                        cell.fill = PatternFill('solid', fgColor='B7D9AE')
                    cell.alignment = Alignment(vertical='center', wrap_text=True)
        pd.DataFrame({'Примітки': notes or ['Немає']}).to_excel(writer, sheet_name='Примітки', index=False)
    return output.getvalue()


def _drive_connection():
    """OAuth token of current signed-in user; does not fabricate refresh credentials."""
    token = st.user.tokens.get('access') if st.user.is_logged_in else None
    folder_id = st.secrets.get('google_drive', {}).get('root_folder_id')
    if not token or not folder_id:
        raise RuntimeError('Для надійного відновлення потрібні вхід через Google та root_folder_id.')
    return build('drive', 'v3', credentials=Credentials(token=token),
                 cache_discovery=False), str(folder_id)


def _checkpoint_identity(subject, grade, user_email, model, files):
    """Scope to uploader, class, subject, model and actual file contents."""
    dig = hashlib.sha256()
    for name, raw, lesson, component in sorted(files, key=lambda x: x[0]):
        dig.update(name.encode('utf-8'))
        dig.update(hashlib.sha256(raw).digest())
        dig.update(str(lesson).encode())
        dig.update(component.encode())
    material = json.dumps([CHECKPOINT_VERSION, user_email, subject.strip(), grade,
                           model, dig.hexdigest()], ensure_ascii=False)
    return hashlib.sha256(material.encode('utf-8')).hexdigest()


def _checkpoint_filename(identity):
    return 'tot_tz_checkpoint_' + identity + '.json'


def _find_checkpoint(drive, folder, name):
    safe_name = name.replace("'", "\'")
    query = f"name = '{safe_name}' and '{folder}' in parents and trashed = false"
    response = drive.files().list(q=query, fields='nextPageToken,files(id,name)',
                                  page_size=10, supportsAllDrives=True,
                                  includeItemsFromAllDrives=True).execute()
    matches = response.get('files', [])
    if len(matches) > 1:
        raise RuntimeError('Знайдено кілька контрольних точок з однаковою назвою.')
    return matches[0]['id'] if matches else None


def _load_checkpoint(drive, file_id):
    if not file_id:
        return {'version': CHECKPOINT_VERSION, 'files': {}, 'visual': {}, 'notes': []}
    raw = drive.files().get_media(fileId=file_id, supportsAllDrives=True).execute()
    obj = json.loads(raw.decode('utf-8') if isinstance(raw, bytes) else raw)
    if obj.get('version') != CHECKPOINT_VERSION:
        raise RuntimeError('Збережений формат контрольної точки несумісний із цією версією.')
    return obj


def _save_checkpoint(drive, folder, name, file_id, state):
    payload = json.dumps(state, ensure_ascii=False, separators=(',', ':')).encode('utf-8')
    media = MediaIoBaseUpload(io.BytesIO(payload), mimetype='application/json', resumable=False)
    if file_id:
        drive.files().update(fileId=file_id, media_body=media,
                             fields='id', supportsAllDrives=True).execute()
        return file_id
    result = drive.files().create(body={'name': name, 'parents': [folder],
                                         'mimeType': 'application/json'},
                                  media_body=media, fields='id',
                                  supportsAllDrives=True).execute()
    return result['id']


def _checkpoint_download(state):
    return json.dumps(state, ensure_ascii=False, indent=2).encode('utf-8')


def _render_tot_tables(tables, notes):
    st.caption('Так — підтверджено перевіркою; Ні — встановлено невідповідність; '
               'Не підтверджено — доказів недостатньо; Частково — підтверджено частину вимоги. '
               'Змістові висновки ШІ ґрунтуються на перевірених цитатах та елементах слайдів.')
    for name, rows in tables.items():
        st.subheader(name)
        if rows:
            df = pd.DataFrame(rows)
            st.dataframe(df.style.map(_fmt_color), hide_index=True,
                         width='stretch', height=min(510, 90 + 37 * len(df)))
    st.download_button('Завантажити три таблиці Excel',
                       data=_xlsx_bytes(tables, notes),
                       file_name='perevirka_TZ_TOT.xlsx',
                       mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                       key='tot_download_xlsx')
    with st.expander(f'Примітки ({len(notes)})'):
        for note in dict.fromkeys(notes):
            st.write(note)

def _diagnose_model(model, api_key):
    """One tiny, explicitly requested API probe; never sends educational files."""
    url = f'https://generativelanguage.googleapis.com/v1beta/models/{model}'
    result = {'Модель': model, 'Доступ у каталозі': 'Не визначено',
              'Генерація': 'Не запускалася', 'Пояснення': ''}
    with httpx.Client(timeout=httpx.Timeout(20.0, connect=8.0)) as client:
        try:
            meta = client.get(url, params={'key': api_key})
        except httpx.RequestError as exc:
            result['Пояснення'] = f'Помилка з’єднання під час перевірки каталогу: {type(exc).__name__}'
            return result
        result['Доступ у каталозі'] = f'HTTP {meta.status_code}'
        if meta.status_code != 200:
            try:
                error = meta.json().get('error', {})
                result['Пояснення'] = str(error.get('message', ''))[:350]
            except (ValueError, TypeError, AttributeError):
                pass
            return result
        body = {'contents': [{'role': 'user', 'parts': [{'text': 'Відповідай одним словом: ТАК'}]}],
                'generationConfig': {'maxOutputTokens': 100, 'temperature': 0}}
        try:
            response = client.post(url + ':generateContent', params={'key': api_key},
                                   json=body, timeout=httpx.Timeout(65.0, connect=8.0))
        except httpx.TimeoutException as exc:
            result['Генерація'] = 'Тайм-аут'
            result['Пояснення'] = f'{type(exc).__name__}: модель не відповіла за відведений час'
            return result
        except httpx.RequestError as exc:
            result['Генерація'] = 'Мережева помилка'
            result['Пояснення'] = type(exc).__name__
            return result
        result['Генерація'] = f'HTTP {response.status_code}'
        if response.status_code == 200:
            result['Пояснення'] = 'Короткий запит виконано. Це не гарантує обробку великих файлів.'
        else:
            try:
                error = response.json().get('error', {})
                result['Пояснення'] = (str(error.get('status', '')) + ': ' +
                                       str(error.get('message', '')))[:500]
            except (ValueError, TypeError, AttributeError):
                result['Пояснення'] = response.text[:200]
            retry_after = response.headers.get('Retry-After')
            if retry_after:
                result['Пояснення'] += f' | Retry-After: {retry_after}'
    return result


def render_tot_tz_review():
    st.title('Перевірка ТЗ для ТОТ')
    if st.secrets.get('OPENROUTER_ENABLED', False):
        if st.session_state.get('_tot_openrouter_daily_exhausted'):
            st.warning('OpenRouter: вичерпано денний ліміт безкоштовних моделей. ' 
                       'Повторні API-запити у поточній сесії вимкнено; локальна перевірка працює.')
        st.caption('Резервний провайдер OpenRouter увімкнено: викликається тільки після недоступності Google AI.')
    else:
        st.caption('Резервний провайдер вимкнено. Матеріали передаються лише до Google AI.')
    with st.expander('Діагностика доступності моделей (без навчальних файлів)'):
        st.caption('Одна коротка перевірка вибраної моделі. Кожне натискання витрачає один API-запит, якщо модель доступна.')
        diag_models = ['gemini-3.1-flash-lite', 'gemini-3.5-flash-lite',
                       'gemini-3.8-flash', 'gemma-4-26b-a4b-it', 'gemma-4-31b-it']
        diag_model = st.selectbox('Модель для тесту', diag_models, key='tot_diag_model')
        if st.button('Перевірити цю модель', key='tot_diag_button'):
            diag_key = st.secrets.get('GEMINI_API_KEY', '')
            if not diag_key:
                st.error('GEMINI_API_KEY не налаштовано у Streamlit Secrets.')
            else:
                with st.spinner('Виконую короткий тест API'):
                    st.session_state['tot_diagnostic_result'] = _diagnose_model(diag_model, diag_key)
        if 'tot_diagnostic_result' in st.session_state:
            st.json(st.session_state['tot_diagnostic_result'])
    st.caption('Пункт 3.2 · завантаження папками або ZIP · три таблиці · один рядок на урок')
    st.warning('Для змістової перевірки дані файлів передаються до Gemini API, а за увімкненого резерву — також до OpenRouter. Переконайтеся, що таке передавання дозволено.')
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
    external_enabled = str(st.secrets.get('OPENROUTER_ENABLED', False)).lower() in ('true', '1', 'yes', 'on')
    external_available = external_enabled and bool(str(st.secrets.get('OPENROUTER_API_KEY', '')).strip())
    ai_available = bool(ai_key) or external_available
    ai_model = st.secrets.get('GEMINI_MODEL', 'gemini-3.1-flash-lite')
    backup_model = st.secrets.get('GEMINI_BACKUP_MODEL', BACKUP_MODEL_DEFAULT)
    third_model = str(st.secrets.get('GEMINI_THIRD_MODEL', THIRD_MODEL_DEFAULT)).strip()
    if third_model in ('gemini-2.5-flash-lite', 'gemini-2.5-flash'):
        third_model = THIRD_MODEL_DEFAULT
    st.caption('Порядок текстової перевірки: Gemini 3.1 Flash Lite → Gemini 3.5 Flash Lite → '
               'Gemini 3.8 Flash → Gemma 4 26B → Gemma 4 31B (також для слайдів, якщо API приймає зображення). '
               'Візуальну перевірку слайдів також може виконувати OpenRouter, якщо повертає потрібні докази. '
               'Успішні результати зберігаються після кожної частини.')
    st.caption('Змістові критерії перевіряють Gemma / Gemini лише за дослівними доказами з файлу. '
               'Збіг без доказу не зараховується; модель не вирішує питання автоматичного допуску.')
    if not recognized or not subject.strip():
        return

    # Persistent checkpoint is tied to the exact materials and user, not a lesson number alone.
    identity = _checkpoint_identity(subject, grade, str(st.user.get('email') or ''),
                                    ai_model, recognized)
    checkpoint_key = 'tot_checkpoint_' + identity
    checkpoint_id_key = 'tot_checkpoint_id_' + identity
    name = _checkpoint_filename(identity)
    if checkpoint_key not in st.session_state:
        try:
            drive, folder = _drive_connection()
            remote_id = _find_checkpoint(drive, folder, name)
            state = _load_checkpoint(drive, remote_id)
            st.session_state[checkpoint_key] = state
            st.session_state[checkpoint_id_key] = remote_id
        except Exception as exc:
            st.warning('Не вдалося відновити контрольну точку Google Drive: ' + str(exc))
            st.session_state[checkpoint_key] = {
                'version': CHECKPOINT_VERSION, 'files': {}, 'visual': {}, 'notes': []}
            st.session_state[checkpoint_id_key] = None
    state = st.session_state[checkpoint_key]
    # Normalize historical saved positives; do not requery Gemini.
    for saved_item in state.get('files', {}).values():
        if isinstance(saved_item, dict) and isinstance(saved_item.get('row'), dict):
            for criterion, value in list(saved_item['row'].items()):
                if value == 'Так*':
                    saved_item['row'][criterion] = 'Так'
    # Upgrade old checkpoints: a technically processed file with unverified AI
    # criteria is NOT a completed content review. Reuse its existing technical row.
    state.setdefault('partial', {})
    for old_key, old_record in list(state.get('files', {}).items()):
        if not isinstance(old_record, dict):
            continue
        old_row = old_record.get('row', {})
        kind = {'Конспект': 'teacher', 'Робочий аркуш': 'worksheet',
                'Презентація': 'presentation'}.get(old_record.get('table'))
        if kind is None or not isinstance(old_row, dict):
            continue
        required = ([*CRITERIA[kind]] if kind == 'teacher' else
                    ['Типи завдань', 'Рівні складності', 'Поля відповідей', 'Рефлексія',
                     'Глосарій', 'Призначення'] if kind == 'worksheet' else
                    ['Візуалізація ключових моментів', 'Підтримка заняття / відеоуроку'])
        if any(str(old_row.get(k, '?')).startswith('?') for k in required):
            state['partial'].setdefault(old_key, old_record)
            del state['files'][old_key]
    done = set(state.get('files', {}))
    all_lessons = sorted({lesson for _, _, lesson, _ in recognized})
    complete = []
    for lesson in all_lessons:
        entries = [(n, b, c) for n, b, ln, c in recognized if ln == lesson]
        if all(f'{lesson}|{comp}' in done for comp in {c for _, _, c in entries}):
            complete.append(lesson)
    st.write(f'Збережено результатів за компонентами: **{len(done)}**; '
             f'повністю завершено уроків: **{len(complete)}/{len(all_lessons)}**; '
             f'у черзі на змістову перевірку: **{len(state.get("partial", {}))}**.')
    st.caption('За один запуск обробляємо весь пакет. Успішні результати зберігаються; '
               'після недоступності Gemini технічна перевірка триває без повторних запитів.')

    def persist():
        nonlocal state
        # Update session first; never discard valid progress on temporary Drive error.
        st.session_state[checkpoint_key] = state
        drive, folder = _drive_connection()
        file_id = st.session_state[checkpoint_id_key]
        new_id = _save_checkpoint(drive, folder, name, file_id, state)
        st.session_state[checkpoint_id_key] = new_id

    def report_state():
        tables = {'Конспект': [], 'Робочий аркуш': [], 'Презентація': []}
        merged_items = dict(state.get('partial', {}))
        merged_items.update(state.get('files', {}))
        for key, stored in merged_items.items():
            table = stored.get('table')
            if table in tables:
                tables[table].append(stored['row'])
        # Include absent components of a lesson as soon as any result is ready.
        for lesson in all_lessons:
            if not any(int(r['Урок']) == lesson for rows in tables.values() for r in rows):
                continue
            for title in tables:
                if not any(int(r['Урок']) == lesson for r in tables[title]):
                    tables[title].append({'Предмет': subject.strip(), 'Клас': grade,
                                          'Урок': lesson, 'Формат': 'Немає / не перевірено'})
        for table in tables:
            tables[table].sort(key=lambda x: int(x['Урок']))
        provenance = [f'Урок {key.split("|")[0]}, компонент {key.split("|")[1]}: '
                      + ', '.join(item.get('models_used') or [])
                      for key, item in state.get('files', {}).items()
                      if item.get('models_used')]
        return tables, list(problems) + provenance + state.get('notes', [])

    unfinished = max(0, len({f'{ln}|{comp}' for _, _, ln, comp in recognized}) - len(done))
    if unfinished:
        st.info(f'Незавершених компонентів: {unfinished}. Раніше завершені перевірки '
                'повторно не надсилаються до Gemini. Знак ? означає, що зміст ще не перевірено.')
    run_label = ('Завершити змістову перевірку' if state.get('partial')
                 else 'Перевірити весь пакет')
    if st.button(run_label, type='primary', key='tot_run_bulk'):

        try:
            # Preflight: do not spend Gemini tokens when persistent saving is unavailable.
            persist()
        except Exception as exc:
            st.error('Запуск зупинено до звернень до Gemini: немає надійного '
                     'збереження на Google Drive. ' + str(exc))
        else:
            if external_available:
                st.info('OpenRouter налаштований як резервний провайдер. Після невдач Google змістова перевірка продовжиться через OpenRouter.')
            if not ai_available:
                st.warning('Немає активного ключа Gemini або OpenRouter: змістові критерії залишаться у черзі.')
            grouped = defaultdict(lambda: defaultdict(list))
            extraction = st.progress(0, text='Підготовка локальних файлів')
            for i, (fname, raw, lesson, component) in enumerate(recognized, 1):
                try:
                    parsed = _cached_extract(fname, raw, component)
                    grouped[lesson][component].append((fname, parsed, raw))
                except Exception as exc:
                    state.setdefault('notes', []).append(
                        f'{fname}: помилка читання: {type(exc).__name__}: {exc}')
                extraction.progress(i / len(recognized),
                                    text=f'Підготовлено {i}/{len(recognized)} файлів (без Gemini)')
            extraction.empty()
            remaining_lessons = [lesson for lesson in sorted(grouped)
                                 if any(f'{lesson}|{comp}' not in state['files']
                                        for comp in grouped[lesson])]
            current_lessons = remaining_lessons[:LESSONS_PER_CLICK]
            if not current_lessons:
                st.success('Усі доступні уроки вже опрацьовані; результати відновлено.')
            else:
                counter = st.progress(0, text='Перевірка критеріїв Gemini / OpenRouter')
                halted = False
                gemini_unavailable = not ai_available
                state.setdefault('partial', {})
                for lesson_index, lesson in enumerate(current_lessons):
                    for component, title in [('teacher', 'Конспект'),
                                             ('worksheet', 'Робочий аркуш'),
                                             ('presentation', 'Презентація')]:
                        options = grouped[lesson].get(component, [])
                        if not options:
                            continue
                        fkey = f'{lesson}|{component}'
                        if fkey in state['files']:
                            continue
                        favorite = '.pptx' if component == 'presentation' else '.docx'
                        fname, parsed, raw = next(
                            ((n, r, b) for n, r, b in options if n.lower().endswith(favorite)),
                            options[0])
                        row = _base_row(subject.strip(), grade, lesson)
                        row['Файл'] = PurePosixPath(fname).name
                        content = {key: '?' for key in CRITERIA[component]}
                        # Коли Gemini тимчасово недоступний, технічні показники
                        # все одно формуються й зберігаються для всього пакета.
                        if gemini_unavailable:
                            _apply_result(row, component, parsed, content)
                            state['partial'][fkey] = {
                                'table': title, 'row': row, 'reason': 'Gemini тимчасово недоступний'}
                            try:
                                persist()
                            except Exception as save_exc:
                                halted = True
                                st.error('Помилка збереження: ' + str(save_exc))
                                break
                            continue
                        try:
                            ai_cache_key = hashlib.sha256((component + '\0' + ai_model + '\0' +
                                                           parsed['text']).encode('utf-8')).hexdigest()
                            state.setdefault('ai_cache', {})
                            if ai_cache_key in state['ai_cache']:
                                content = state['ai_cache'][ai_cache_key]
                            elif ai_available and parsed['text'].strip() and component != 'presentation':
                                text_progress = state.setdefault('text_chunks', {}).setdefault(ai_cache_key, {})
                                content = _gemini_evaluate(
                                    parsed['text'], component, ai_key, ai_model,
                                    chunk_state=text_progress, checkpoint=persist)
                                state['ai_cache'][ai_cache_key] = content
                                state.setdefault('ai_cache_models', {})[ai_cache_key] = ', '.join(
                                    dict.fromkeys(v.get('model', ai_model)
                                                  for v in text_progress.values()))
                                persist()  # Completion checkpoint: avoid repeated full-document analysis.
                            _apply_result(row, component, parsed, content)
                            used_models = []
                            if component != 'presentation' and parsed['text'].strip():
                                used_models = [state.get('ai_cache_models', {}).get(
                                    ai_cache_key, ai_model)]
                            if component == 'presentation':
                                teacher_options = grouped[lesson].get('teacher', [])
                                teacher_text = ''
                                if teacher_options:
                                    preferred = next(((n, r, b) for n, r, b in teacher_options
                                                      if n.lower().endswith('.docx')),
                                                     teacher_options[0])
                                    teacher_text = preferred[1].get('text', '')
                                if ai_available and teacher_text:
                                    visual_key = hashlib.sha256((ai_model + '\0' +
                                        hashlib.sha256(raw).hexdigest() + '\0' +
                                        hashlib.sha256(teacher_text.encode('utf-8')).hexdigest()
                                        ).encode('utf-8')).hexdigest()
                                    vstate = state.setdefault('visual', {}).setdefault(visual_key, {})
                                    # PPTX: спершу беремо PDF-версію ТОГО САМОГО уроку.
                                    # Число слайдів/16:9 у таблиці лишається виміряним з PPTX.
                                    # PDF — тільки джерело зображень для візуальної перевірки.
                                    visual_name, visual_raw = fname, raw
                                    if fname.lower().endswith('.pptx'):
                                        pdf_pair = _matching_pdf_presentation(
                                            options, fname, parsed.get('slides'))
                                        if pdf_pair:
                                            visual_name, _, visual_raw = pdf_pair
                                            state.setdefault('notes', []).append(
                                                f'Урок {lesson}: візуальну перевірку презентації '
                                                f'проведено за PDF «{PurePosixPath(visual_name).name}»; '
                                                'число слайдів установлено за PPTX. '
                                                'Тотожність змісту двох версій автоматично не доведена.')
                                    try:
                                        visual, purpose, evidence = _verify_visuals(
                                            visual_name, visual_raw, teacher_text, subject.strip(), grade,
                                            ai_key, ai_model, state=vstate, checkpoint=persist)
                                    except SlideRenderingError as exc:
                                        # Пошкодження/збій LibreOffice не перериває інші уроки.
                                        # Не видаємо технічну помилку за невідповідність ТЗ.
                                        visual, purpose = '?', '?'
                                        evidence = [
                                            'Візуальний аналіз НЕ виконано: ' + str(exc),
                                            'Підрахунок слайдів PPTX і перевірка 16:9 залишаються чинними.'
                                        ]
                                    row['Візуалізація ключових моментів'] = visual
                                    row['Підтримка заняття / відеоуроку'] = purpose
                                    state.setdefault('notes', []).extend(
                                        f'Урок {lesson} · {fname}: {n}' for n in evidence)
                            if component == 'presentation':
                                used_models = sorted(set(
                                    ([vstate.get('points_model')] if vstate.get('points_model') else []) +
                                    [x.get('model') for x in vstate.get('batches', {}).values() if x.get('model')]))
                            # Mark complete only when every required content check ran.
                            if component == 'presentation':
                                content_pending = (str(row.get('Візуалізація ключових моментів', '?')).startswith('?')
                                                   or str(row.get('Підтримка заняття / відеоуроку', '?')).startswith('?')
                                                   or any(v.get('error') for v in vstate.get('batches', {}).values())
                                                   if teacher_text and ai_available else True)
                            else:
                                content_pending = (not parsed['text'].strip() or
                                                   any(str(row.get(k, '?')).startswith('?') for k in
                                                       (CRITERIA['teacher'] if component == 'teacher' else
                                                        ['Типи завдань', 'Рівні складності', 'Поля відповідей',
                                                         'Рефлексія', 'Глосарій', 'Призначення'])))
                            if content_pending:
                                state['partial'][fkey] = {
                                    'table': title, 'row': row,
                                    'reason': 'Змістові критерії ще не завершено',
                                    'file_hash': hashlib.sha256(raw).hexdigest(),
                                }
                                persist()
                                continue
                            state['partial'].pop(fkey, None)
                            state['files'][fkey] = {'table': title, 'row': row,
                                                    'models_used': used_models,
                                                    'file_hash': hashlib.sha256(raw).hexdigest()}
                            persist()
                        except (GeminiTransientError, GeminiOutputError) as exc:
                            # Не блокуємо весь пакет після API-помилки одного документа.
                            # Google-моделі мають окремі cooldown, а OpenRouter викликається
                            # на наступних незавершених частинах незалежно від Google.
                            _apply_result(row, component, parsed, content)
                            state['partial'][fkey] = {
                                'table': title, 'row': row, 'reason': str(exc)}
                            st.warning(f'Урок {lesson}, {title}: {exc} '
                                       'Компонент залишено у черзі; наступні файли продовжимо через доступні провайдери.')
                            note = f'Урок {lesson}, {title}: {exc}'
                            notes = state.setdefault('notes', [])
                            if note not in notes:
                                notes.append(note)
                            try:
                                persist()
                            except Exception as save_exc:
                                halted = True
                                st.error('Не вдалося зберегти контрольну точку: ' + str(save_exc))
                                break
                            continue
                        except Exception as exc:
                            halted = True
                            st.error(f'Урок {lesson}, {title}: перевірку призупинено: '
                                     f'{type(exc).__name__}: {exc}. '
                                     'Успішні частини залишилися в контрольній точці.')
                            break
                    counter.progress((lesson_index + 1) / len(current_lessons),
                                     text=f'Перевірено уроків у цьому запуску: '
                                          f'{lesson_index + 1}/{len(current_lessons)}')
                    if halted:
                        break
                counter.empty()
                if not halted:
                    if gemini_unavailable:
                        st.info('Технічну перевірку збережено. Змістовий аналіз очікує доступного API-провайдера.')
                    else:
                        st.success('Доступні компоненти пакета перевірено й збережено.')

    # Show results even if Gemini failed or processing was interrupted.
    tables, notes = report_state()
    if any(tables.values()):
        _render_tot_tables(tables, notes)
    st.caption('Повна змістова перевірка можлива тільки після успішних відповідей Gemini або OpenRouter. '
               'Технічно перевірені документи зі знаком ? не вважаються повністю перевіреними.')
    st.download_button('Резервна копія прогресу (JSON)',
                       data=_checkpoint_download(state),
                       file_name='tot_checkpoint_backup.json', mime='application/json',
                       key='tot_checkpoint_backup')
