"""Попередня візуальна експертиза PDF-сторінок і вбудованих зображень DOCX.

Не змінює мовний модуль. Для PDF аналізує зображення всієї сторінки,
тому також бачить векторні карти, підписи, діаграми та верстку.
Для DOCX аналізує підтримувані вкладені графічні файли без прив'язки до сторінки.
"""

import base64
import json
import re
import time
from io import BytesIO
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen
from zipfile import BadZipFile, ZipFile
from PIL import Image, ImageOps, UnidentifiedImageError

import pymupdf

from agent import API_URL, MODEL
from gemini_limits import wait_for_request_slot

MAX_ITEMS = 80  # захист від необмеженої кількості запитів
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
            total = len(pdf)
            for i, page in enumerate(pdf):
                if len(items) >= MAX_ITEMS:
                    notes.append(f'PDF має {total} сторінок; за один документ передбачено максимум {MAX_ITEMS}.')
                    break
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
                    if len(items) >= MAX_ITEMS:
                        notes.append(f'У DOCX більше ніж {MAX_ITEMS} зображень; решту не передано.')
                        break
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


def review_visual_item(item, subject, grade, api_key, model=MODEL, notify=None):
    """Надсилає справжнє зображення до Gemini (inline_data) й повертає структуровану оцінку."""
    if not api_key:
        raise ValueError('Не знайдено GEMINI_API_KEY у Streamlit Secrets.')

    prompt = (
        'Ти — аналітик попередньої візуальної експертизи навчальних матеріалів. '
        'ЗОБРАЖЕННЯ, яке передано в цьому запиті, є джерелом для аналізу. '
        'Оціни лише фактично видимі карти, схеми, графіки, фотографії, підписи, '
        'одиниці вимірювання, умовні позначення, візуальну читабельність і '
        'відповідність ілюстрацій навчальному контексту. '
        'Перевір очевидні внутрішні суперечності між графікою та текстом. '
        'Якщо на сторінці немає змістових графічних елементів, поверни статус '
        '"Немає візуальних об’єктів". НЕ роби повну мовну експертизу тексту. '
        'Не заявляй, що перевірив географічні кордони, статистичні показники, '
        'факти або ліцензії за офіційними зовнішніми джерелами: їх не надано. '
        'Для сумнівних наукових фактів використовуй "Потребує перевірки". '
        'Виявлення проблеми має спиратися на ВИДИМИЙ елемент. '
        'Якщо об’єкт нечитабельний, повідом про це, а не вигадуй. '
        'Статус "Не виявлено" означає лише, що в межах доступного зображення '
        'не помічено проблем, а не офіційну відповідність стандартам. '
        'Поверни ЛИШЕ JSON (без ```), точно з полями: '
        '{"status":"Виявлено|Не виявлено|Потребує перевірки|Немає візуальних об’єктів",'
        '"summary":"короткий висновок",'
        '"findings":[{"object":"що саме зображено",'
        '"issue":"точна візуальна проблема або сумнів",'
        '"recommendation":"що виправити або звірити",'
        '"status":"Виявлено|Потребує перевірки"}]}. '
        'Список findings = [] якщо немає конкретних зауважень. '
        f'Предмет: {subject or "не зазначено"}. Клас: {grade}. '
        f'Місце: {item["location"]}. '
        f'Витягнутий текст сторінки (для контексту, може бути неповним): '
        f'{item["context"][:2600]}'
    )
    payload = {
        'contents': [{'role': 'user', 'parts': [
            {'text': prompt},
            {'inline_data': {'mime_type': item['mime_type'],
                             'data': base64.b64encode(item['data']).decode('ascii')}}
        ]}],
        'generationConfig': {'temperature': 0.1, 'maxOutputTokens': 1800},
    }
    request = Request(
        f'{API_URL}/{model}:generateContent',
        data=json.dumps(payload, ensure_ascii=False).encode('utf-8'),
        headers={'x-goog-api-key': api_key, 'Content-Type': 'application/json'},
        method='POST',
    )
    # Тимчасові збої сервера (5xx): обмежені повтори із затримкою.
    # HTTP 429, проблеми ключа та 404 не повторюємо автоматично.
    delays = (1.5, 4.0)
    for attempt in range(len(delays) + 1):
        if notify:
            notify('request', attempt + 1, len(delays) + 1, None)
        
        try:
            wait_for_request_slot()
            with urlopen(request, timeout=120) as response:
                result = json.load(response)

            if notify:
                notify('success', attempt + 1, len(delays) + 1, None)
            break
        except HTTPError as exc:
            if exc.code in (500, 502, 503, 504) and attempt < len(delays):
                if notify:
                    notify('retry', attempt + 1, len(delays) + 1, f'HTTP {exc.code}')
                time.sleep(delays[attempt])
                continue
            if exc.code == 429:
                raise RuntimeError('Вичерпано квоту Gemini API (HTTP 429).') from None
            if exc.code in (401, 403):
                raise RuntimeError('Немає доступу до Gemini API (HTTP 401/403).') from None
            if exc.code == 404:
                raise RuntimeError(f'Модель {model} не знайдено (HTTP 404).') from None
            if notify:
                notify('failed', attempt + 1, len(delays) + 1, f'HTTP {exc.code}')
            raise RuntimeError(f'Помилка Gemini API: HTTP {exc.code}.') from None
        except (URLError, TimeoutError):
            if attempt < len(delays):
                if notify:
                    notify('retry', attempt + 1, len(delays) + 1, 'Помилка з’єднання або тайм-аут')
                time.sleep(delays[attempt])
                continue
            if notify:
                notify('failed', attempt + 1, len(delays) + 1, 'Помилка з’єднання або тайм-аут')
            raise RuntimeError('Проблема з підключенням до Gemini API.') from None

    candidates = result.get('candidates') or []
    parts = ((candidates[0].get('content') or {}).get('parts') or []) if candidates else []
    text = '\n'.join(p.get('text', '') for p in parts if isinstance(p, dict)).strip()
    if not text:
        raise RuntimeError('Gemini не повернув текст візуальної експертизи.')
    cleaned = re.sub(r'^```(?:json)?\s*|\s*```$', '', text, flags=re.I).strip()
    try:
        parsed = json.loads(cleaned)
    except json.JSONDecodeError:
        return {'status': 'Потребує перевірки',
                'summary': 'Модель повернула неструктурований висновок; потрібна ручна перевірка.',
                'findings': [{'object': 'Зображення', 'issue': text[:1200],
                              'recommendation': 'Перевірити повідомлення моделі.',
                              'status': 'Потребує перевірки'}]}
    if not isinstance(parsed, dict):
        raise RuntimeError('Gemini повернув некоректний формат візуальної експертизи.')
    valid = {'Виявлено', 'Не виявлено', 'Потребує перевірки', 'Немає візуальних об’єктів'}
    status = str(parsed.get('status', 'Потребує перевірки'))
    if status not in valid:
        status = 'Потребує перевірки'
    findings = parsed.get('findings') if isinstance(parsed.get('findings'), list) else []
    findings = [f for f in findings if isinstance(f, dict)][:20]
    if findings and status in ('Не виявлено', 'Немає візуальних об’єктів'):
        status = 'Потребує перевірки'
    return {'status': status, 'summary': str(parsed.get('summary', ''))[:1800],
            'findings': findings}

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

                    if len(items) >= max_items:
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


# Оптимізація: кілька незалежних візуальних об'єктів в одному запиті.
# Усі об'єкти передаються фактично; висновок повертається ОКРЕМО для кожного.
def review_visual_batch(items, subject, grade, api_key, model=MODEL, notify=None):
    """Аналізує 1–2 об'єкти за один виклик Gemini; повертає {id: результат}.

    За некоректної відповіді не вигадує результатів: викликає помилку і
    залишає пакет незавершеним для подальшої перевірки.
    """
    if not items:
        return {}
    if len(items) == 1:
        return {items[0]['id']: review_visual_item(
            items[0], subject, grade, api_key, notify=notify)}
    if len(items) > 2:
        raise ValueError('Один візуальний пакет — максимум два зображення.')
    if not api_key:
        raise ValueError('Не знайдено GEMINI_API_KEY у Streamlit Secrets.')

    instructions = (
        'Ти виконуєш попередню візуальну експертизу навчальних матеріалів. '
        'У запиті ДВА зображення з окремими ідентифікаторами. '
        'Для КОЖНОГО зображення окремо оціни наявні карти, схеми, діаграми, '
        'фотографії, підписи, осі, одиниці вимірювання, читабельність, '
        'внутрішні суперечності та відповідність навчальному контексту. '
        'НЕ пропускай жодного зображення, не змішуй зауваження. '
        'Не вигадуй джерел, фактів, зображень або нормативних посилань. '
        'Не здійснюй повну мовну перевірку тексту сторінки. '
        'Недостовірні зовнішні факти позначай «Потребує перевірки». '
        'Коли змістових графічних об’єктів немає, використовуй статус '
        '«Немає візуальних об’єктів». '
        'Відповідь ЛИШЕ валідним JSON-об’єктом: '
        '{"results":[{"id":"ідентифікатор",'
        '"status":"Виявлено|Не виявлено|Потребує перевірки|Немає візуальних об’єктів",'
        '"summary":"короткий висновок",'
        '"findings":[{"object":"об’єкт", "issue":"проблема",'
        '"recommendation":"виправлення",'
        '"status":"Виявлено|Потребує перевірки"}]}]}. '
        'У results має бути рівно два записи з ідентифікаторами із запиту. '
        'Якщо проблем немає, findings=[]. '
        f'Предмет: {subject or "не зазначено"}. Клас: {grade}.'
    )
    parts = [{'text': instructions}]
    for index, item in enumerate(items, 1):
        parts.append({'text': (
            f'ЗОБРАЖЕННЯ {index}; id={item["id"]}; місце={item["location"]}. '
            f'Контекст: {item.get("context", "")[:1400]}'
        )})
        parts.append({'inline_data': {
            'mime_type': item['mime_type'],
            'data': base64.b64encode(item['data']).decode('ascii')
        }})
    payload = {
        'contents': [{'role':'user', 'parts':parts}],
        'generationConfig': {'temperature':0.1, 'maxOutputTokens':3600,
                             'responseMimeType':'application/json'},
    }
    request = Request(
        f'{API_URL}/{model}:generateContent',
        data=json.dumps(payload, ensure_ascii=False).encode('utf-8'),
        headers={'x-goog-api-key': api_key, 'Content-Type':'application/json'},
        method='POST'
    )
    delays = (1.5, 4.0)
    for attempt in range(len(delays)+1):
        if notify:
            notify('request', attempt+1, len(delays)+1, None)
        
        try:
            wait_for_request_slot()
            with urlopen(request, timeout=120) as response:
                response_data = json.load(response)

            if notify:
                notify('success', attempt+1, len(delays)+1, None)
            break
        except HTTPError as exc:
            if exc.code in (500,502,503,504) and attempt < len(delays):
                if notify:
                    notify('retry', attempt+1, len(delays)+1, f'HTTP {exc.code}')
                time.sleep(delays[attempt])
                continue
            if exc.code == 429:
                raise RuntimeError('Вичерпано квоту Gemini API (HTTP 429).') from None
            if exc.code in (401,403):
                raise RuntimeError('Немає доступу до Gemini API (HTTP 401/403).') from None
            if exc.code == 404:
                raise RuntimeError(f'Модель {model} не знайдено (HTTP 404).') from None
            raise RuntimeError(f'Помилка Gemini API: HTTP {exc.code}.') from None
        except (URLError, TimeoutError):
            if attempt < len(delays):
                if notify:
                    notify('retry', attempt+1, len(delays)+1, 'Помилка з’єднання або тайм-аут')
                time.sleep(delays[attempt])
                continue
            raise RuntimeError('Проблема з підключенням до Gemini API.') from None

    candidates = response_data.get('candidates') or []
    raw_parts = ((candidates[0].get('content') or {}).get('parts') or []) if candidates else []
    raw = '\n'.join(p.get('text','') for p in raw_parts if isinstance(p,dict)).strip()
    if not raw:
        raise RuntimeError('Gemini не повернув відповіді для візуального пакета.')
    raw = re.sub(r'^```(?:json)?\s*|\s*```$', '', raw, flags=re.I).strip()
    try:
        parsed = json.loads(raw)
    except json.JSONDecodeError:
        raise RuntimeError('Gemini повернув некоректний JSON візуального пакета.') from None
    entries = parsed.get('results') if isinstance(parsed, dict) else None
    expected = {item['id'] for item in items}
    if not isinstance(entries, list) or len(entries) != len(items) or (
        any(not isinstance(x,dict) for x in entries)
    ) or {x.get('id') for x in entries} != expected:
        raise RuntimeError('Gemini не повернув окремий результат для кожного зображення.')
    statuses = {'Виявлено','Не виявлено','Потребує перевірки','Немає візуальних об’єктів'}
    output = {}
    for entry in entries:
        status = entry.get('status')
        if status not in statuses:
            status = 'Потребує перевірки'
        findings = entry.get('findings') if isinstance(entry.get('findings'),list) else []
        findings = [f for f in findings if isinstance(f,dict)][:20]
        if findings and status in ('Не виявлено','Немає візуальних об’єктів'):
            status = 'Потребує перевірки'
        output[entry['id']] = {
            'status':status, 'summary':str(entry.get('summary',''))[:1800],
            'findings':findings,
        }
    return output
