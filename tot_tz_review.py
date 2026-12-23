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
import time
import io
import json
import re
from collections import defaultdict
from pathlib import PurePosixPath
from zipfile import BadZipFile, ZipFile

import httpx
from gemini_limits import (wait_for_request_slot, pause_after_quota_error,
                           record_response_usage, GeminiQuotaPaused)
from google.oauth2.credentials import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload
import pandas as pd
import pymupdf
import streamlit as st
from docx import Document

# Використовуємо спільний засіб виявлення візуальних об’єктів із основного аналізатора.
from visual_review import collect_visual_items
from material_uploads import scan_documents_cached, cached_archive_inventory, upload_fingerprint
from technical_matrix import matrix_workbook
from pptx import Presentation

from docx_page_counter import count_document_extent
from tz_checks import count_extent as fallback_count_extent

MIN_SLIDES = 10
MIN_WORKSHEET_PAGES = 1
CHECKPOINT_VERSION = 4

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
    parts = name.replace(chr(92), '/').split('/')
    if any(' '.join(p.lower().replace('_',' ').replace('-',' ').split()).startswith(
            ('допоміжні файли','допоміжні матеріали','додаткові матеріали','additional files','auxiliary'))
            for p in parts[:-1]):
        return 'auxiliary'
    n = PurePosixPath(name.replace(chr(92), '/')).name.lower()
    n = ' '.join(re.sub(r'[_–—-]+',' ',n).split())
    if any(v in n for v in ('робочий зошит', 'робочий аркуш', 'worksheet')):
        return 'worksheet'
    if any(v in n for v in ('посібник учителя', 'посібник вчителя', 'учительський посібник',
                            'конспект', 'teacher guide', 'методичний посібник',
                            'навчально методичні матеріали для вчительства',
                            'навчально методичні матеріали для вчителя',
                            'навчально методичні матеріали для учителя',
                            'методичні матеріали для вчительства')):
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


def _files(source: str, uploads, fingerprint=None):
    indexed, problems = scan_documents_cached(source, uploads, st.session_state, fingerprint=fingerprint)
    return [(item.name, item) for item in indexed], problems


def _source_digest(source):
    # Ідентичний до попередньої версії SHA-256 реальних байтів.
    return source.sha256 if hasattr(source, 'sha256') else hashlib.sha256(source).hexdigest()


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


def _extract(filename, raw, component, *, include_text=True):
    ext = PurePosixPath(filename).suffix.lower()
    data = {'format': ext[1:].upper(), 'text': '', 'pages': None,
            'slides': None, 'ratio': '?', 'font': '—', 'pdf_confidence': None}
    if ext == '.docx':
        doc = Document(io.BytesIO(raw))
        if include_text:
            data['text'] = _text_docx(doc)
        data['font'] = _font_check(doc)
        extinfo = count_document_extent(filename, raw, fallback_count_extent)
        data['pages'] = extinfo.get('count')
        if data['pages'] is not None:
            data['pages'] = int(data['pages'])
    elif ext == '.pdf':
        with pymupdf.open(stream=raw, filetype='pdf') as pdf:
            data['pages'] = len(pdf)
            if include_text:
                data['text'] = '\n'.join(page.get_text('text') for page in pdf)
        if component == 'presentation':
            n, info, conf = _pdf_slide_count(raw)
            data.update(slides=n, ratio='16:9 (усі)' if n is not None else '?',
                        pdf_confidence=conf, pdf_info=info)
    elif ext == '.pptx':
        prs = Presentation(io.BytesIO(raw))
        data['slides'] = len(prs.slides)
        data['ratio'] = 'Так' if _ratio_ok(prs.slide_width, prs.slide_height) else 'Ні'
        if include_text:
            data['text'] = '\n'.join(shape.text for s in prs.slides for shape in s.shapes
                                     if getattr(shape, 'has_text_frame', False))
    return data


class GeminiOutputError(RuntimeError):
    """Output formatting failure, not a problem with the educational material."""


class GeminiTransientError(RuntimeError):
    """Temporary Gemini/network failure. Leave this component pending for a later run."""



def _parse_gemini_response(response):
    if not isinstance(response, dict):
        raise GeminiOutputError('Некоректна структура відповіді Gemini.')
    candidates = response.get('candidates') or []
    if not candidates:
        raise GeminiOutputError('Gemini не повернув кандидата відповіді.')
    candidate = candidates[0]
    if not isinstance(candidate, dict) or candidate.get('finishReason') not in (None, 'STOP'):
        raise GeminiOutputError('Gemini не завершив відповідь; результат не збережено.')
    parts = (candidate.get('content') or {}).get('parts') or []
    content = '\n'.join(p['text'] for p in parts
                         if isinstance(p, dict) and not p.get('thought', False)
                         and isinstance(p.get('text'), str))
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


def _gemini_evaluate_chunk(text, component, api_key, model):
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
    try:
        parsed = _gemini_json([{'text': prompt}], api_key, model, expected='text')
        incoming = parsed.get('items', [])
    except GeminiOutputError:
        # The model failed to format output; do not mislabel any criterion as a failure.
        raise
    if (len(incoming) != len(names)
            or any(not isinstance(item, dict)
                   or not isinstance(item.get('criterion'), str)
                   or not isinstance(item.get('present'), bool)
                   or not isinstance(item.get('evidence'), list)
                   or not all(isinstance(q, str) for q in item['evidence'])
                   for item in incoming)
            or {item['criterion'] for item in incoming} != set(names)):
        raise GeminiOutputError('Неповна або некоректна перевірка критеріїв; фрагмент не завершено.')
    result = {name: 'Не підтверджено' for name in names}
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
            result[name] = 'Так'
    return result




def _gemini_evaluate(text, component, api_key, model, *,
                     chunk_cache=None, checkpoint=None):
    # Зберігаємо кожен завершений фрагмент окремо; не чекаємо завершення
    # всього великого документа, щоб зберегти витрачені токени.
    cache = chunk_cache if chunk_cache is not None else {}
    result = {name: 'Не підтверджено' for name in CRITERIA[component]}
    for start in range(0, len(text), 65000):
        chunk = text[max(0, start - 1000):start + 65000]
        material = json.dumps(
            ['tot-text-v1', model, component,
             [(name, DEFINITIONS[name]) for name in CRITERIA[component]], chunk],
            ensure_ascii=False, separators=(',', ':')
        )
        cache_key = hashlib.sha256(material.encode('utf-8')).hexdigest()
        cached = cache.get(cache_key)
        if (not isinstance(cached, dict) or set(cached) != set(result)
                or any(value not in ('Так', 'Не підтверджено') for value in cached.values())):
            cached = _gemini_evaluate_chunk(chunk, component, api_key, model)
            cache[cache_key] = cached
            if checkpoint:
                checkpoint()
        for name, status in cached.items():
            if status == 'Так':
                result[name] = status
    return result


class SlideRenderingError(RuntimeError):
    """Технічна неможливість візуалізувати слайди, НЕ порушення ТЗ."""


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
    """Знайти однозначну відповідну PDF-версію, читаючи кандидатів по одному."""
    pdf_options = [(name, source) for name, source in options
                   if name.lower().endswith('.pdf')]
    if not pdf_options or not isinstance(pptx_slides, int):
        return None
    valid = []
    for name, source in pdf_options:
        try:
            n, _, confidence = _pdf_slide_count(source.getvalue())
            if n == pptx_slides and confidence == 'Умовно':
                valid.append((name, source))
        except (RuntimeError, ValueError, OSError):
            continue
    if len(valid) == 1 and len(pdf_options) == 1:
        return valid[0]
    stem = PurePosixPath(original_name).stem.lower().replace('_', ' ').replace('-', ' ').strip()
    exact = [item for item in valid if
             PurePosixPath(item[0]).stem.lower().replace('_', ' ').replace('-', ' ').strip() == stem]
    return exact[0] if len(exact) == 1 else None


def _gemini_json(parts, api_key, model, expected=None):
    """Валідація відповіді, обмежені повтори явно відхилених HTTP 5xx."""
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
              'maxOutputTokens': 4096}
    if response_schema:
        config['responseSchema'] = response_schema
    body = {'contents': [{'role': 'user', 'parts': parts}],
            'generationConfig': config}
    url = f'https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent'
    # Той самий HTTP-запит, лише якщо сервер явно повернув тимчасову помилку.
    # Успішні відповіді та невизначені результати після тайм-ауту не повторюємо.
    delays = (15, 30, 60)
    for attempt in range(len(delays) + 1):
        wait_for_request_slot()
        with httpx.Client(timeout=120.0) as client:
            try:
                response = client.post(url, params={'key': api_key}, json=body)
            except (httpx.TimeoutException, httpx.NetworkError, httpx.RemoteProtocolError) as exc:
                raise GeminiTransientError('Gemini: помилка з’єднання; автоматичний повтор вимкнено.') from exc
        status = response.status_code
        if status not in (500, 502, 503, 504) or attempt == len(delays):
            break
        time.sleep(delays[attempt])
    if status == 429:
        pause_after_quota_error(response.headers.get('Retry-After'))
        raise GeminiQuotaPaused('Gemini HTTP 429: квоту вичерпано; нові запити призупинено.')
    if status in (500, 502, 503, 504):
        raise GeminiTransientError(f'Gemini HTTP {status}; вичерпано спроби автоматичного відновлення.')
    if status >= 400:
        raise RuntimeError(f'Gemini HTTP {status}; перевірка не виконана.')
    try:
        data = response.json()
        record_response_usage(data)
        obj = _parse_gemini_response(data)
        if expected == 'visual' and (not isinstance(obj.get('links'), list)
                or not isinstance(obj.get('supports_lesson'), bool)):
            raise GeminiOutputError('Невірна структура links/supports_lesson.')
        if expected == 'points' and not isinstance(obj.get('points'), list):
            raise GeminiOutputError('Невірна структура points.')
        if expected == 'text' and not isinstance(obj.get('items'), list):
            raise GeminiOutputError('Невірна структура items.')
        return obj
    except ValueError as exc:
        raise GeminiOutputError('Gemini повернув некоректний JSON; повтор вимкнено.') from exc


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
    data = _gemini_json([{'text': prompt}], api_key, model, expected='points')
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
        for start in range(0, len(pdf), batch_size):
            batch = []
            for index in range(start, min(start + batch_size, len(pdf))):
                # Рендер усієї сторінки: схема, карта, таблиця, графік і текст —
                # всі допустимі способи візуалізації; картинки не обов'язкові.
                pix = pdf[index].get_pixmap(matrix=pymupdf.Matrix(1.25, 1.25), alpha=False)
                batch.append((index + 1, pix.tobytes('jpeg', jpg_quality=78)))
            yield batch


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
    if points is None:
        try:
            points = _teacher_key_points(teacher_text, api_key, model)
        except GeminiOutputError:
            raise
        state['points'] = points
        if checkpoint:
            checkpoint()
    if not points:
        return '?', '?', ['Ключові моменти конспекту не підтверджені цитатами.']
    batches = _render_slide_batches(pdf_raw)
    items = [{'point_id': i + 1, 'label': p['label']} for i, p in enumerate(points)]
    batch_results = state.setdefault('batches', {})
    for batch in batches:
        batch_id = str(batch[0][0])
        if batch_id in batch_results:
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
        except GeminiOutputError:
            raise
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
                                   'supports': response.get('supports_lesson') is True}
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


def _xlsx_bytes(tables, notes, inventory=None, *, use_ai=True):
    first = next((row for rows in tables.values() for row in rows), {})
    # Retain actual ТОТ assessments and their existing values; the exporter
    # only restores the approved column-by-criterion format.
    return matrix_workbook(tables, list(dict.fromkeys(notes)), inventory or [],
        subject=first.get('Предмет',''), grade=first.get('Клас'),
        mode_note=('Комплексна перевірка ТОТ: локальні формальні критерії та отримані структуровані висновки ШІ.'
                   if use_ai else 'Перевірка ТЗ ТОТ без ШІ: тільки формальні критерії; змістові критерії не оцінювалися.'))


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
        dig.update(bytes.fromhex(_source_digest(raw)))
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
                                  pageSize=100, supportsAllDrives=True,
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


def _render_tot_tables(tables, notes, inventory=None, *, use_ai=True):
    st.caption('Так — підтверджено перевіркою; Ні — встановлено невідповідність; '
               'Не підтверджено — доказів недостатньо; Частково — підтверджено частину вимоги. '
               'Змістові висновки ШІ ґрунтуються на перевірених цитатах та елементах слайдів.')
    for tab, rows in zip(st.tabs(list(tables)), tables.values()):
        if rows:
            df = pd.DataFrame(rows)
            tab.dataframe(df.style.map(_fmt_color), hide_index=True,
                         use_container_width=True, height=min(510, 90 + 37 * len(df)))
    st.download_button('Завантажити три таблиці Excel',
                       data=_xlsx_bytes(tables, notes, inventory, use_ai=use_ai),
                       file_name='perevirka_TZ_TOT.xlsx',
                       mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                       key='tot_download_xlsx')
    with st.expander(f'Примітки ({len(notes)})'):
        for note in dict.fromkeys(notes):
            st.write(note)

def render_tot_tz_review(subject, grade, mode, uploads, show_step, start, use_ai=True, progress_callback=None, upload_identity=None, resume_callback=None):
    fingerprint = upload_fingerprint(mode, uploads) if upload_identity is None else upload_identity
    files, issues = _files(mode, uploads, fingerprint)
    recognized, problems = [], list(issues)
    for filename, raw in files:
        lesson = _lesson(filename)
        component = _component(filename)
        if component == 'auxiliary':
            continue
        if lesson is None or component is None:
            problems.append(f'{filename}: не встановлено номер уроку або компонент; пропущено')
            continue
        recognized.append((filename, raw, lesson, component))
    st.caption(f'Знайдено файлів: {len(files)}; розпізнано: {len(recognized)}; зауважень: {len(problems)}')
    diagnostics = []

    ai_key = st.secrets.get('GEMINI_API_KEY', '') if use_ai else ''
    ai_model = st.secrets.get('GEMINI_MODEL', 'gemini-3.1-flash-lite')
    if use_ai:
        st.caption('Змістові критерії перевіряє Gemini лише за дослівними доказами з файлу. '
                   'Збіг без доказу не зараховується; модель не вирішує питання автоматичного допуску.')
    if not recognized or not subject.strip():
        return

    # Persistent checkpoint is tied to the exact materials and user, not a lesson number alone.
    identity = _checkpoint_identity(subject, grade, str(st.user.get('email') or ''),
                                    ai_model if use_ai else "local-only", recognized)
    checkpoint_key = 'tot_checkpoint_' + identity
    checkpoint_id_key = 'tot_checkpoint_id_' + identity
    name = _checkpoint_filename(identity)
    drive_connection = None
    last_saved_digest = None
    if checkpoint_key not in st.session_state:
        try:
            drive_connection = _drive_connection()
            drive, folder = drive_connection
            remote_id = _find_checkpoint(drive, folder, name)
            state = _load_checkpoint(drive, remote_id)
            st.session_state[checkpoint_key] = state
            st.session_state[checkpoint_id_key] = remote_id
            if remote_id:
                last_saved_digest = hashlib.sha256(json.dumps(state, ensure_ascii=False, separators=(',', ':')).encode('utf-8')).digest()
        except Exception as exc:
            diagnostics.append('Не вдалося відновити контрольну точку Google Drive: ' + str(exc))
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
    done = set(state.get('files', {}))
    all_lessons = sorted({lesson for _, _, lesson, _ in recognized})
    complete = []
    for lesson in all_lessons:
        entries = [(n, b, c) for n, b, ln, c in recognized if ln == lesson]
        if all(f'{lesson}|{comp}' in done for comp in {c for _, _, c in entries}):
            complete.append(lesson)
    st.write(f'Збережено результатів за компонентами: **{len(done)}**; '
             f'повністю завершено уроків: **{len(complete)}/{len(all_lessons)}**.')

    local_pending = 0

    def persist(force=False):
        nonlocal state, drive_connection, last_saved_digest, local_pending
        # Результат одразу доступний у сесії.
        st.session_state[checkpoint_key] = state
        # Тільки локальні результати можна групувати: відновлення не коштує токенів.
        # Для кожної успішної частини AI зберігаємо попередню гарантію запису одразу.
        if not use_ai and not force:
            local_pending += 1
            if local_pending < 3:
                return
        payload = json.dumps(state, ensure_ascii=False, separators=(',', ':')).encode('utf-8')
        digest = hashlib.sha256(payload).digest()
        if digest == last_saved_digest:
            local_pending = 0
            return
        try:
            if drive_connection is None:
                drive_connection = _drive_connection()
            drive, folder = drive_connection
            file_id = st.session_state[checkpoint_id_key]
            if not file_id:
                file_id = _find_checkpoint(drive, folder, name)
            new_id = _save_checkpoint(drive, folder, name, file_id, state)
            st.session_state[checkpoint_id_key] = new_id
            last_saved_digest = digest
            local_pending = 0
        except Exception as exc:
            drive_connection = None
            note = 'Google Drive: прогрес збережено лише в поточній сесії. ' + str(exc)
            if note not in diagnostics:
                diagnostics.append(note)

    def report_state():
        tables = {'Конспект': [], 'Робочий аркуш': [], 'Презентація': []}
        for key, stored in state.get('files', {}).items():
            table = stored.get('table')
            if table in tables:
                tables[table].append(stored['row'])
        # Include absent components of a lesson as soon as any result is ready.
        for lesson in all_lessons:
            for title in tables:
                if not any(int(r['Урок']) == lesson for r in tables[title]):
                    tables[title].append({'Предмет': subject.strip(), 'Клас': grade,
                                          'Урок': lesson, 'Формат': ('Не перевірено' if any(ln == lesson and {'teacher':'Конспект','worksheet':'Робочий аркуш','presentation':'Презентація'}[comp] == title for _, _, ln, comp in recognized) else 'Не знайдено')})
        for table in tables:
            tables[table].sort(key=lambda x: int(x['Урок']))
        return tables, list(dict.fromkeys(list(problems) + state.get('notes', [])))

    if start:
        show_step(3)
        if use_ai and not ai_key:
            st.error('GEMINI_API_KEY не налаштовано; змістову перевірку не запускали.')
            return
        grouped = defaultdict(lambda: defaultdict(list))
        extraction = st.empty()
        def progress(value, text=''):
            if progress_callback:
                progress_callback(value, text)
            else:
                extraction.progress(value, text=text)
        # Групуємо лише індексовані джерела, а не байти чи всі витягнуті тексти.
        for i, (fname, source, lesson, component) in enumerate(recognized, 1):
            grouped[lesson][component].append((fname, source))
            progress(0.15 * i / len(recognized),
                     text=f'Проіндексовано {i}/{len(recognized)} файлів (без Gemini)')

        def choose_document(options, component):
            # Як раніше, перевага Word/PPTX; пошкоджені кандидати не блокують
            # наступний доступний варіант. Зберігається тільки поточний файл.
            favorite = '.pptx' if component == 'presentation' else '.docx'
            ordered = sorted(options, key=lambda pair: not pair[0].lower().endswith(favorite))
            for fname, source in ordered:
                try:
                    raw = source.getvalue()
                    parsed = _extract(fname, raw, component, include_text=use_ai)
                    return fname, parsed, raw, source
                except Exception as exc:
                    note = f'{fname}: помилка читання: {type(exc).__name__}: {exc}'
                    if note not in state.setdefault('notes', []):
                        state['notes'].append(note)
                    diagnostics.append(note)
            return None

        def teacher_text_for(options):
            chosen = choose_document(options, 'teacher')
            return chosen[1].get('text', '') if chosen is not None else ''
        remaining_lessons = [lesson for lesson in sorted(grouped)
                             if any(f'{lesson}|{comp}' not in state['files']
                                    for comp in grouped[lesson])]
        current_lessons = remaining_lessons
        if not current_lessons:
            extraction.empty()
            st.success('Усі доступні уроки вже опрацьовані; результати відновлено.')
        else:
            counter = extraction
            progress(0.15, text='Перевірка критеріїв' if use_ai else 'Перевірка ТЗ без ШІ')
            halted = False
            for lesson_index, lesson in enumerate(current_lessons):
                lesson_teacher_text = None
                for component, title in [('teacher', 'Конспект'),
                                         ('worksheet', 'Робочий аркуш'),
                                         ('presentation', 'Презентація')]:
                    options = grouped[lesson].get(component, [])
                    if not options:
                        continue
                    fkey = f'{lesson}|{component}'
                    if fkey in state['files']:
                        continue
                    expected_count = len({f'{ln}|{comp}' for _, _, ln, comp in recognized})
                    done_count = len(set(state['files']) & {f'{ln}|{comp}' for _, _, ln, comp in recognized})
                    progress(min(.99, .15 + .85 * done_count / max(1, expected_count)),
                             text=f'Компонент {done_count+1}/{expected_count}')
                    raw = visual_raw = None
                    chosen = choose_document(options, component)
                    if chosen is None:
                        persist()
                        continue
                    fname, parsed, raw, source = chosen
                    del chosen
                    if component == 'teacher':
                        lesson_teacher_text = parsed.get('text', '')
                    row = _base_row(subject.strip(), grade, lesson)
                    for folder in reversed(fname.replace(chr(92), '/').split('/')[:-1]):
                        match = re.match(r'(?i)^\s*урок\s*[_ .-]*\d{1,3}[ _.:–—-]+(.*)$', folder)
                        if match:
                            row['Тема уроку'] = match.group(1).strip()
                            break
                    row['Файл'] = PurePosixPath(fname).name
                    if component == 'teacher':
                        row['Обсяг'] = f"{parsed['pages']} стор." if parsed['pages'] is not None else 'Не встановлено'
                    content = {key: ('?' if use_ai else 'Не оцінювалося') for key in CRITERIA[component]}
                    try:
                        ai_cache_key = hashlib.sha256((component + '\0' + ai_model + '\0' +
                                                       parsed['text']).encode('utf-8')).hexdigest()
                        state.setdefault('ai_cache', {})
                        if ai_cache_key in state['ai_cache']:
                            content = state['ai_cache'][ai_cache_key]
                        elif ai_key and parsed['text'].strip() and component != 'presentation':
                            content = _gemini_evaluate(
                                parsed['text'], component, ai_key, ai_model,
                                chunk_cache=state.setdefault('ai_chunks', {}),
                                checkpoint=persist,
                            )
                            state['ai_cache'][ai_cache_key] = content
                            persist()  # Save the completed Gemini call immediately.
                        _apply_result(row, component, parsed, content)
                        if not use_ai and component == 'presentation':
                            row['Візуалізація ключових моментів'] = 'Не оцінювалося'
                        if use_ai and component == 'presentation':
                            if lesson_teacher_text is None:
                                lesson_teacher_text = teacher_text_for(grouped[lesson].get('teacher', []))
                            teacher_text = lesson_teacher_text
                            if ai_key and teacher_text:
                                visual_key = hashlib.sha256((ai_model + '\0' +
                                    _source_digest(source) + '\0' +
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
                                        visual_name, pdf_source = pdf_pair
                                        visual_raw = pdf_source.getvalue()
                                        state.setdefault('notes', []).append(
                                            f'Урок {lesson}: візуальну перевірку презентації '
                                            f'проведено за PDF «{PurePosixPath(visual_name).name}»; '
                                            'число слайдів установлено за PPTX. '
                                            'Тотожність змісту двох версій автоматично не доведена.')
                                try:
                                    visual, purpose, evidence = _verify_visuals(
                                        visual_name, visual_raw, teacher_text, subject.strip(), grade,
                                        ai_key, ai_model, state=vstate, checkpoint=persist)
                                except SlideRenderingError:
                                    raise
                                row['Візуалізація ключових моментів'] = visual
                                row['Підтримка заняття / відеоуроку'] = purpose
                                state.setdefault('notes', []).extend(
                                    f'Урок {lesson} · {fname}: {n}' for n in evidence)
                        state['files'][fkey] = {'table': title, 'row': row,
                                                'file_hash': _source_digest(source)}
                        persist()
                        completed_now = len(set(state['files']) & {f'{ln}|{comp}' for _, _, ln, comp in recognized})
                        progress(min(.99,.15+.85*completed_now/max(1,expected_count)),
                                 text=f'Опрацьовано {completed_now}/{expected_count}')
                    except (GeminiQuotaPaused, GeminiTransientError, GeminiOutputError, SlideRenderingError) as exc:
                        # API-збій зупиняє пакет, не витрачаючи токени на наступні компоненти.
                        # Помилка локальної візуалізації не блокує інші компоненти.
                        note = f'Урок {lesson}, {title}: {exc}'
                        diagnostics.append(note)
                        notes = state.setdefault('notes', [])
                        if note not in notes:
                            notes.append(note)
                        # Зберігаємо вже завершені частини, але НЕ створюємо
                        # state[files][fkey], щоб не позначати компонент готовим.
                        try:
                            persist()
                        except Exception as save_exc:
                            halted = True
                            diagnostics.append('Не вдалося зберегти контрольну точку: ' + str(save_exc))
                            break
                        if not isinstance(exc, SlideRenderingError):
                            halted = True
                            break
                        continue
                    except Exception as exc:
                        halted = True
                        diagnostics.append(f'Урок {lesson}, {title}: перевірку призупинено: '
                                 f'{type(exc).__name__}: {exc}. '
                                 'Успішні частини залишилися в контрольній точці.')
                        break
                    finally:
                        raw = visual_raw = None
                expected_now = {f'{ln}|{comp}' for _, _, ln, comp in recognized}
                completed_now = len(expected_now & set(state['files']))
                progress(min(0.99, 0.15 + 0.85 * completed_now / max(1, len(expected_now))),
                                 text=f'Завершено компонентів: {completed_now}/{len(expected_now)}')
                if halted:
                    break
            extraction.empty()
        persist(force=True)

    # Show results even if Gemini failed or processing was interrupted.
    tables, notes = report_state()
    expected = {f'{lesson}|{component}' for _, _, lesson, component in recognized}
    pending = expected - set(state['files'])
    if not pending and not problems and not issues:
        show_step(4)
        if progress_callback:
            progress_callback(1.0, 'Перевірку завершено')
        st.success('Перевірку пакета завершено.')
    elif start or any(tables.values()):
        if progress_callback:
            finished = len(expected & set(state['files']))
            progress_callback(min(.99,.15+.85*finished/max(1,len(expected))), f'Частково: {finished}/{len(expected)}')
        st.warning(f'Перевірка неповна: залишилось компонентів — {len(pending)}; проблеми з файлами — {len(problems)}.')
        if pending and resume_callback:
            resume_callback()
    if diagnostics:
        st.caption('Є технічні повідомлення. Деталі — у діагностиці. За недоступності Drive завантажте резервну копію.')
    if any(tables.values()):
        inventory = []
        for fname, raw in files:
            lesson, component = _lesson(fname), _component(fname)
            fmt = PurePosixPath(fname).suffix[1:].upper()
            selected = state.get('files', {}).get(f'{lesson}|{component}', {})
            is_selected = selected.get('file_hash') == _source_digest(raw) and selected.get('row', {}).get('Файл') == PurePosixPath(fname).name
            row = selected.get('row', {}) if is_selected else {}
            inventory.append([lesson, fname, component or 'Не визначено', fmt, row.get('Обсяг', row.get('Слайди (мін. 10)')), 'слайди' if component == 'presentation' else 'сторінки', 'Основний опрацьований файл' if is_selected else 'Допоміжний матеріал; лише облік' if component=='auxiliary' else 'Окремий результат не сформовано'])
        if mode == 'ZIP-архів' and uploads is not None:
            try:
                for entry in cached_archive_inventory(mode, uploads, st.session_state, fingerprint=fingerprint):
                    name = entry['name']
                    inventory.append([_lesson(name),name,'Допоміжний матеріал' if _component(name)=='auxiliary' else 'Інший файл',
                                      PurePosixPath(name).suffix[1:].upper() or 'Без розширення',
                                      None,None,'Лише облік; зміст не перевірявся.'])
            except (OSError, BadZipFile, RuntimeError, ValueError) as exc:
                notes.append(f'Не вдалося сформувати інвентар додаткових файлів: {exc}')
        _render_tot_tables(tables, notes, inventory, use_ai=use_ai)
    with st.expander('Діагностика'):
        for note in dict.fromkeys(diagnostics + problems):
            st.write(note)
    with st.expander('Збереження прогресу'):
        st.download_button('Резервна копія прогресу (JSON)',
                       data=_checkpoint_download(state),
                       file_name='tot_checkpoint_backup.json', mime='application/json',
                       key='tot_checkpoint_backup')
