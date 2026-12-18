"""Попередня візуальна експертиза PDF-сторінок і вбудованих зображень DOCX.

Не змінює мовний модуль. Для PDF аналізує зображення всієї сторінки,
тому також бачить векторні карти, підписи, діаграми та верстку.
Для DOCX аналізує підтримувані вкладені графічні файли без прив'язки до сторінки.
"""

import base64
import json
import re
import hashlib
from copy import deepcopy
from io import BytesIO
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen
from zipfile import BadZipFile, ZipFile
from PIL import Image, ImageOps, UnidentifiedImageError

import pymupdf

from agent import API_URL, MODEL
from gemini_limits import (wait_for_request_slot, pause_after_quota_error,
                           record_response_usage)

MAX_ITEMS = None  # Усі об'єкти, без обрізання документа на 80-му.
MAX_INLINE_BYTES = 3_000_000


MAX_SOURCE_IMAGE_BYTES = 30_000_000


def prepare_visual_image(data, mime_type):
    """Стиснути велике зображення перед Gemini без зміни оригіналу."""

    if len(data) <= MAX_INLINE_BYTES:
        return data, mime_type

    if len(data) > MAX_SOURCE_IMAGE_BYTES:
        return None, None

    try:
        with Image.open(BytesIO(data)) as source:
            if source.width * source.height > 40_000_000:
                return None, None

            image = ImageOps.exif_transpose(source)
            image = image.convert("RGBA")

            background = Image.new(
                "RGB", image.size, (255, 255, 255)
            )
            background.paste(image, mask=image.getchannel("A"))

            for max_side in (2400, 2000, 1600, 1200):
                resized = background.copy()
                resized.thumbnail(
                    (max_side, max_side),
                    Image.Resampling.LANCZOS
                )

                for quality in (85, 75, 65):
                    output = BytesIO()
                    resized.save(
                        output,
                        format="JPEG",
                        quality=quality,
                        optimize=True
                    )

                    optimized = output.getvalue()

                    if len(optimized) <= MAX_INLINE_BYTES:
                        return optimized, "image/jpeg"

    except (UnidentifiedImageError, OSError, ValueError):
        return None, None

    return None, None


def collect_visual_items(file):
    """Повертає (елементи, застереження); кожен елемент містить bytes зображення."""
    data = file.getvalue()
    name = file.name.lower()
    items, notes = [], []

    if name.endswith('.pdf'):
        with pymupdf.open(stream=data, filetype='pdf') as pdf:
            for i, page in enumerate(pdf):
                # Візуалізація ЦІЛОЇ сторінки включає векторні об'єкти й підписи.
                pix = page.get_pixmap(matrix=pymupdf.Matrix(1.25, 1.25), alpha=False)
                image = pix.tobytes('jpeg', jpg_quality=65)
                # Для аномально великих сторінок зменшуємо роздільність.
                if len(image) > MAX_INLINE_BYTES:
                    pix = page.get_pixmap(matrix=pymupdf.Matrix(0.8, 0.8), alpha=False)
                    image = pix.tobytes('jpeg', jpg_quality=55)
                if len(image) > MAX_INLINE_BYTES:
                    notes.append(f'Сторінка PDF {i + 1}: зображення надто велике; пропущено.')
                    continue
                items.append({'id': f'pdf-{i + 1}', 'location': f'Сторінка PDF {i + 1}',
                              'mime_type': 'image/jpeg', 'data': image,
                              'context': page.get_text('text')[:2600]})
    elif name.endswith('.docx'):
        try:
            with ZipFile(BytesIO(data)) as archive:
                members = sorted(n for n in archive.namelist()
                                 if n.startswith('word/media/') and not n.endswith('/'))
                for i, path in enumerate(members, 1):
                    ext = path.rsplit('.', 1)[-1].lower() if '.' in path else ''
                    mime = {'png': 'image/png', 'jpg': 'image/jpeg',
                            'jpeg': 'image/jpeg', 'webp': 'image/webp'}.get(ext)
                    if not mime:
                        notes.append(f'{path}: формат не підтримано автоматично ({ext}).')
                        continue
                    
                    if archive.getinfo(path).file_size > MAX_SOURCE_IMAGE_BYTES:
                        notes.append(
                            f'{path}: зображення перевищує 30 МБ; '
                            'потрібна окрема перевірка.'
                        )
                        continue

                    image = archive.read(path)
                    original_size = len(image)

                    image, optimized_mime = prepare_visual_image(
                        image, mime
                    )

                    if image is None:
                        notes.append(
                            f'{path}: автоматична оптимізація '
                            'не вдалася; зображення не перевірено.'
                        )
                        continue

                    if original_size > MAX_INLINE_BYTES:
                        notes.append(
                            f'{path}: зображення оптимізовано '
                            'для передавання до Gemini.'
                        )

                    mime = optimized_mime

                    items.append({'id': f'docx-{i}', 'location': f'Зображення DOCX № {i}: {path.rsplit("/", 1)[-1]}',
                                  'mime_type': mime, 'data': image,
                                  'context': ''})
                if not members:
                    notes.append('У DOCX не знайдено окремих файлів зображень.')
        except BadZipFile as exc:
            raise ValueError('Не вдалося відкрити зображення DOCX: пошкоджений файл.') from exc
    elif name.endswith('.pptx'):
        return _pptx_visual_items(data, MAX_ITEMS)
    else:
        raise ValueError('Для візуальної експертизи потрібен PDF, DOCX або PPTX.')

    return items, notes


# ------------------ ПРЕЗЕНТАЦІЇ PPTX ------------------
# Обробляємо структуру PowerPoint через стандартну бібліотеку Python,
# щоб не вимагати встановлення нових залежностей Streamlit.
import posixpath
import xml.etree.ElementTree as ET

_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'
_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'


def _pptx_slide_files(names):
    matches = []
    for name in names:
        m = re.fullmatch(r'ppt/slides/slide(\d+)\.xml', name)
        if m:
            matches.append((int(m.group(1)), name))
    return sorted(matches)


def _pptx_relationships(archive, slide_path):
    folder, filename = slide_path.rsplit('/', 1)
    rel_path = folder + '/_rels/' + filename + '.rels'
    if rel_path not in archive.namelist():
        return {}
    root = ET.fromstring(archive.read(rel_path))
    rels = {}
    for node in root.findall(f'{{{_REL}}}Relationship'):
        target = node.get('Target', '')
        rel_id = node.get('Id')
        typ = node.get('Type', '')
        external = node.get('TargetMode') == 'External'
        if external:
            absolute = target
        elif target.startswith('/'):
            absolute = target.lstrip('/')
        else:
            absolute = posixpath.normpath(posixpath.join(folder, target))
        if rel_id:
            rels[rel_id] = {'path': absolute, 'type': typ, 'external': external}
    return rels


def extract_pptx_content(data):
    """Витяг тексту й посилань по слайдах, без припущень щодо макета."""
    blocks, links = [], []
    try:
        with ZipFile(BytesIO(data)) as archive:
            slides = _pptx_slide_files(archive.namelist())
            if not slides:
                raise ValueError('У PPTX не знайдено слайдів.')
            for slide_no, slide_path in slides:
                root = ET.fromstring(archive.read(slide_path))
                # Кожен текстовий блок (shape) збираємо окремо.
                all_shapes = root.findall(f'.//{{{_P}}}sp')
                text_blocks = []
                for shape in all_shapes:
                    paragraphs = []
                    for paragraph in shape.findall(f'.//{{{_A}}}p'):
                        text = ''.join(t.text or '' for t in paragraph.findall(f'.//{{{_A}}}t'))
                        if text.strip():
                            paragraphs.append(text)
                    if paragraphs:
                        text_blocks.append('\n'.join(paragraphs))
                if text_blocks:
                    blocks.append((f'Слайд PPTX {slide_no}', '\n\n'.join(text_blocks)))
                for rel in _pptx_relationships(archive, slide_path).values():
                    if rel['external'] and 'hyperlink' in rel['type']:
                        links.append((f'Слайд PPTX {slide_no}', rel['path']))
    except (BadZipFile, ET.ParseError) as exc:
        raise ValueError('Не вдалося відкрити PPTX: некоректний або пошкоджений файл.') from exc
    return blocks, links


def _pptx_visual_items(data, max_items):
    items, notes = [], []
    try:
        with ZipFile(BytesIO(data)) as archive:
            names = set(archive.namelist())
            slides = _pptx_slide_files(names)
            if not slides:
                raise ValueError('У презентації PPTX не знайдено слайдів.')
            for slide_no, slide_path in slides:
                root = ET.fromstring(archive.read(slide_path))
                rels = _pptx_relationships(archive, slide_path)
                location = f'Слайд PPTX {slide_no}'
                context = ' '.join(t.text or '' for t in root.findall(f'.//{{{_A}}}t'))[:2600]
                if root.findall(f'.//{{{_C}}}chart'):
                    notes.append(f'{location}: вбудовані діаграми PowerPoint як векторний макет не візуалізовано; для повної перевірки експортуйте презентацію у PDF.')
                images_found = False
                for blip in root.findall(f'.//{{{_A}}}blip'):
                    ref = blip.get(f'{{{_R}}}embed')
                    if not ref or ref not in rels:
                        continue
                    asset = rels[ref]['path']
                    if asset not in names:
                        continue
                    ext = asset.rsplit('.', 1)[-1].lower() if '.' in asset else ''
                    mime = {'png':'image/png', 'jpg':'image/jpeg', 'jpeg':'image/jpeg', 'webp':'image/webp'}.get(ext)
                    if not mime:
                        notes.append(f'{location}: зображення {asset} у форматі {ext} не підтримано; для повної перевірки експортуйте презентацію у PDF.')
                        continue
                   
                    info = archive.getinfo(asset)

                    if info.file_size > MAX_SOURCE_IMAGE_BYTES:
                        notes.append(
                            f'{location}: зображення перевищує 30 МБ; '
                            'потрібна окрема перевірка.'
                        )
                        continue

                    image = archive.read(asset)
                    original_size = len(image)

                    image, optimized_mime = prepare_visual_image(
                        image, mime
                    )

                    if image is None:
                        notes.append(
                            f'{location}: автоматична оптимізація '
                            'не вдалася; зображення не перевірено.'
                        )
                        continue

                    if original_size > MAX_INLINE_BYTES:
                        notes.append(
                            f'{location}: зображення оптимізовано '
                            'для передавання до Gemini.'
                        )

                    mime = optimized_mime

                    if max_items is not None and len(items) >= max_items:
                        notes.append(f'PPTX: перевищено ліміт {max_items} зображень, решту пропущено.')
                        return items, notes
                    images_found = True
                    items.append({'id': f'pptx-{slide_no}-{len(items)+1}',
                                  'location': f'{location}, зображення {posixpath.basename(asset)}',
                                  'mime_type': mime, 'data': image,
                                  'context': context})
                # Слайди, зібрані зі стандартних фігур PowerPoint, не є
                # растровими зображеннями; не заявляємо, що бачили їхню верстку.
                if not images_found and root.findall(f'.//{{{_P}}}sp'):
                    notes.append(f'{location}: текст опрацьовується, але графічні фігури й макет слайда не візуалізовано; для повної перевірки експортуйте в PDF.')
    except (BadZipFile, ET.ParseError) as exc:
        raise ValueError('Не вдалося витягнути графічні матеріали PPTX.') from exc
    return items, notes


# Візуальний аналіз одного або двох зображень за один запит.
# Кешуються тільки валідні відповіді, окремо для кожного зображення.
_VISUAL_CACHE_KEY = "_visual_validated_item_cache_v1"
_VISUAL_INSTRUCTIONS = (
    'Ти — аналітик попередньої візуальної експертизи навчальних матеріалів. '
    'У запиті одне або два справжні зображення з окремими ідентифікаторами. '
    'Для КОЖНОГО зображення окремо оціни лише фактично видимі карти, схеми, '
    'графіки, діаграми, фотографії, підписи, осі, одиниці вимірювання, '
    'умовні позначення, читабельність, верстку, відповідність ілюстрацій '
    'навчальному контексту та очевидні внутрішні суперечності графіки і тексту. '
    'Не пропускай зображення, не змішуй зауваження. Не здійснюй повну мовну '
    'експертизу. Не вигадуй зображень, фактів, джерел, нормативних посилань. '
    'Не заявляй, що звірив кордони, статистику, факти або ліцензії з офіційними '
    'зовнішніми джерелами: їх не надано. Сумнівні зовнішні або наукові '
    'факти позначай «Потребує перевірки». Кожна проблема має спиратися '
    'на видимий елемент. Якщо об’єкт нечитабельний, прямо повідом про це. '
    'Якщо змістових графічних елементів немає, статус '
    '«Немає візуальних об’єктів». Статус «Не виявлено» означає тільки, '
    'що в доступному зображенні не помічено проблем, а не офіційну відповідність. '
    'Поверни ЛИШЕ валідний JSON-об’єкт: '
    '{"results":[{"id":"ідентифікатор",'
    '"status":"Виявлено|Не виявлено|Потребує перевірки|Немає візуальних об’єктів",'
    '"summary":"короткий висновок",'
    '"findings":[{"object":"що саме зображено",'
    '"issue":"точна видима проблема чи сумнів",'
    '"recommendation":"що виправити або звірити",'
    '"status":"Виявлено|Потребує перевірки"}]}]}. '
    'У results має бути рівно один запис для кожного переданого ідентифікатора. '
    'Список findings=[] якщо немає конкретних зауважень.'
)

_STATUSES = {
    'Виявлено', 'Не виявлено', 'Потребує перевірки',
    'Немає візуальних об’єктів'
}
_FINDING_STATUSES = {'Виявлено', 'Потребує перевірки'}


def _session_visual_cache():
    """Не переносити відповіді між авторизованими користувачами."""
    try:
        import streamlit as st
        from streamlit.runtime.scriptrunner import get_script_run_ctx
        if get_script_run_ctx() is not None:
            user = getattr(st, 'user', None)
            owner = str(user.get('sub') or user.get('email') or '') if user is not None else ''
            if owner:
                owner_key = _VISUAL_CACHE_KEY + '_owner'
                if st.session_state.get(owner_key) != owner:
                    st.session_state[_VISUAL_CACHE_KEY] = {}
                    st.session_state[owner_key] = owner
                return st.session_state.setdefault(_VISUAL_CACHE_KEY, {})
    except (ImportError, AttributeError, RuntimeError):
        pass
    # Поза Streamlit використовуйте явно переданий visual_cache.
    return {}


def _visual_key(item, subject, grade, model):
    """Той самий вміст, контекст, модель та критерії — той самий результат."""
    metadata = json.dumps(
        ['v1', _VISUAL_INSTRUCTIONS, model, subject, grade,
         item['location'], item.get('context', '')[:2600], item['mime_type'],
         hashlib.sha256(item['data']).hexdigest()],
        ensure_ascii=False, separators=(',', ':'), default=str
    )
    return hashlib.sha256(metadata.encode('utf-8')).hexdigest()


def _validated_result(entry):
    # Відсутні поля не підмінюємо порожніми списками або вигаданим статусом.
    if not isinstance(entry, dict):
        return None
    status = entry.get('status')
    summary = entry.get('summary')
    findings = entry.get('findings')
    if (not isinstance(status, str) or status not in _STATUSES
            or not isinstance(summary, str) or not summary.strip()
            or not isinstance(findings, list)):
        return None
    cleaned = []
    for finding in findings:
        if not isinstance(finding, dict):
            return None
        fields = ('object', 'issue', 'recommendation', 'status')
        if any(not isinstance(finding.get(key), str) or not finding[key].strip()
               for key in fields):
            return None
        if finding['status'] not in _FINDING_STATUSES:
            return None
        cleaned.append({key: finding[key] for key in fields})
    if findings and status in ('Не виявлено', 'Немає візуальних об’єктів'):
        return None
    if status == 'Виявлено' and not findings:
        return None
    return {'status': status, 'summary': summary, 'findings': cleaned}


def _request_visual_json(items, subject, grade, api_key, model, notify):
    instructions = (
        _VISUAL_INSTRUCTIONS
        + f' Предмет: {subject or "не зазначено"}. Клас: {grade}.'
    )
    parts = [{'text': instructions}]
    for index, item in enumerate(items, 1):
        parts.append({'text': (
            f'ЗОБРАЖЕННЯ {index}; id={item["id"]}; місце={item["location"]}. '
            f'Витягнутий текст (може бути неповним): {item.get("context", "")[:2600]}'
        )})
        parts.append({'inline_data': {
            'mime_type': item['mime_type'],
            'data': base64.b64encode(item['data']).decode('ascii')
        }})
    payload = {
        'contents': [{'role': 'user', 'parts': parts}],
        'generationConfig': {
            'temperature': 0.1, 'maxOutputTokens': 1800 * len(items),
            'responseMimeType': 'application/json'
        },
    }
    request = Request(
        f'{API_URL}/{model}:generateContent',
        data=json.dumps(payload, ensure_ascii=False).encode('utf-8'),
        headers={'x-goog-api-key': api_key, 'Content-Type': 'application/json'},
        method='POST'
    )
    if notify:
        notify('request', 1, 1, None)
    # Один виклик. Без повторів 429, 5xx чи тайм-ауту: сервер міг уже витратити
    # токени, навіть якщо клієнт не отримав відповідь.
    try:
        wait_for_request_slot()
        with urlopen(request, timeout=120) as response:
            response_data = json.load(response)
        record_response_usage(response_data)
    except HTTPError as exc:
        if notify:
            notify('failed', 1, 1, f'HTTP {exc.code}')
        if exc.code == 429:
            pause_after_quota_error(exc.headers.get('Retry-After') if exc.headers else None)
            raise RuntimeError('Вичерпано квоту Gemini API (HTTP 429).') from None
        if exc.code in (401, 403):
            raise RuntimeError('Немає доступу до Gemini API (HTTP 401/403).') from None
        if exc.code == 404:
            raise RuntimeError(f'Модель {model} не знайдено (HTTP 404).') from None
        raise RuntimeError(f'Помилка Gemini API: HTTP {exc.code}.') from None
    except (URLError, TimeoutError):
        if notify:
            notify('failed', 1, 1, 'Помилка з’єднання або тайм-аут')
        raise RuntimeError('Проблема з підключенням до Gemini API.') from None
    except (ValueError, UnicodeError):
        if notify:
            notify('failed', 1, 1, 'Некоректна відповідь API')
        raise RuntimeError('Gemini повернув некоректну відповідь API.') from None

    if not isinstance(response_data, dict):
        raise RuntimeError('Gemini повернув некоректну структуру відповіді.')
    candidates = response_data.get('candidates') or []
    if not candidates or not isinstance(candidates[0], dict):
        raise RuntimeError('Gemini не повернув відповіді для візуального пакета.')
    candidate = candidates[0]
    finish_reason = candidate.get('finishReason')
    if finish_reason not in (None, 'STOP'):
        # Не зберігаємо обірваний або заблокований висновок.
        raise RuntimeError(f'Gemini не завершив візуальний аналіз ({finish_reason}).')
    raw_parts = (candidate.get('content') or {}).get('parts') or []
    raw = '\n'.join(
        part['text'] for part in raw_parts
        if isinstance(part, dict) and not part.get('thought', False)
        and isinstance(part.get('text'), str)
    ).strip()
    if not raw:
        raise RuntimeError('Gemini не повернув текст візуальної експертизи.')
    raw = re.sub(r'^\x60\x60\x60(?:json)?\s*|\s*\x60\x60\x60$', '', raw, flags=re.I).strip()
    try:
        parsed = json.loads(raw)
    except json.JSONDecodeError:
        raise RuntimeError('Gemini повернув некоректний JSON; пакет не завершено.') from None
    entries = parsed.get('results') if isinstance(parsed, dict) else None
    if not isinstance(entries, list):
        raise RuntimeError('У відповіді Gemini відсутній список результатів.')
    return entries


def review_visual_batch(items, subject, grade, api_key, model=MODEL,
                        notify=None, *, visual_cache=None):
    """Аналізує 1–2 елементи; повертає {id: результат}.

    Готові елементи не надсилаються повторно. Якщо пакет неповний, коректні
    окремі результати лишаються в кеші, а виклик сигналізує про незавершеність.
    Для продовження поза сесією app.py має зберігати visual_cache у checkpoint.
    """
    if not items:
        return {}
    if len(items) > 2:
        raise ValueError('Один візуальний пакет — максимум два зображення.')
    ids = [item['id'] for item in items]
    if any(not isinstance(i, str) or not i for i in ids) or len(set(ids)) != len(ids):
        raise ValueError('У візуальному пакеті потрібні унікальні ідентифікатори.')
    for item in items:
        if not isinstance(item['data'], bytes) or not item['data']:
            raise ValueError('Відсутні байти зображення; запит не виконано.')
        if len(item['data']) > MAX_INLINE_BYTES:
            raise ValueError('Зображення перевищує допустимий розмір запиту.')

    cache = visual_cache if visual_cache is not None else _session_visual_cache()
    keys = {item['id']: _visual_key(item, subject, grade, model) for item in items}
    pending = []
    sent_keys = set()
    for item in items:
        key = keys[item['id']]
        if key in cache and _validated_result(cache[key]) is not None:
            continue
        if key not in sent_keys:
            sent_keys.add(key)
            pending.append(item)

    if pending:
        if not api_key:
            raise ValueError('Не знайдено GEMINI_API_KEY у Streamlit Secrets.')
        entries = _request_visual_json(pending, subject, grade, api_key, model, notify)
        expected = {item['id'] for item in pending}
        by_id = {item_id: [] for item_id in expected}
        for entry in entries:
            if isinstance(entry, dict):
                item_id = entry.get('id')
                if isinstance(item_id, str) and item_id in expected:
                    by_id[item_id].append(entry)
        for item_id, matches in by_id.items():
            if len(matches) != 1:
                continue
            result = _validated_result(matches[0])
            if result is not None:
                cache[keys[item_id]] = result
        missing = [i for i in ids if _validated_result(cache.get(keys[i])) is None]
        if missing:
            if notify:
                notify('failed', 1, 1, 'Неповний або некоректний висновок')
            raise RuntimeError(
                f'Не завершено візуальний аналіз {len(missing)} з {len(ids)} '
                'елементів пакета. Готові результати збережено; '
                'для продовження потрібні лише неперевірені елементи.'
            )
        if notify:
            notify('success', 1, 1, None)

    return {i: deepcopy(cache[keys[i]]) for i in ids}


def review_visual_item(item, subject, grade, api_key, model=MODEL,
                       notify=None, *, visual_cache=None):
    """Сумісність з app.py; використовує той самий кеш, що й пакетний аналіз."""
    return review_visual_batch(
        [item], subject, grade, api_key, model=model, notify=notify,
        visual_cache=visual_cache
    )[item['id']]
