"""Перевірка ТЗ для ТОТ: пункт 3.2, три компоненти комплекту.

Одна підсумкова таблиця. Жодної зміни Google Sheets/Drive.
Вміст перевіряється локальними ознаками: позитивний збіг не є
підтвердженням педагогічної якості або функціонального призначення.
"""
import csv
import hashlib
import re
from collections import Counter, defaultdict
from io import BytesIO, StringIO

import pymupdf
import streamlit as st
from docx import Document
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from docx_page_counter import count_document_extent
from tz_checks import count_extent as tz_count_extent

COMPONENTS = {
    'teacher_guide': 'Компонент 1. Конспект для вчителя',
    'worksheet': 'Компонент 2. Робочий аркуш учнівства',
    'presentation': 'Компонент 3. Презентація',
}

# Шаблони виявляють текстові свідчення, а не здійснюють педагогічної експертизи.
SIGNS = {
    'teacher_guide': [
        ('Мета', r'\bмета\s*(?:уроку|заняття)?\s*[:—-]|\bметою\s+уроку'),
        ('Очікувані результати', r'очікуван\w*\s+результат\w*|результат\w*\s+навчання'),
        ('Теоретичне ядро', r'теоретич\w*|основн\w*\s+понятт\w*|ключов\w*\s+понятт\w*'),
        ('Покроковий дизайн уроку', r'хід\s+уроку|етап\w*\s+уроку|послідовн\w*\s+(?:дій|вправ|робот)'),
        ('Рекомендовані джерела та ресурси', r'джерел\w*|ресурс\w*|https?://|літератур\w*'),
        ('Методичні акценти', r'методичн\w*\s+(?:акцент|рекомендац|коментар)|поради\s+вчителю'),
        ('Система оцінювання', r'критері\w*\s+оцінюван\w*|систем\w*\s+оцінюван\w*|формувальн\w*\s+оцінюван\w*'),
        ('Диференціація', r'диференціаці\w*|диференційован\w*|різн\w*\s+рівн\w*\s+складност'),
        ('Рефлексія', r'рефлексі\w*|самооцінюван\w*|що\s+(?:вдалося|дізналися|було\s+складно)'),
        ('Додатки (ключі, тексти, посилання)', r'додат\w*|ключ\w*\s+відповід\w*|https?://'),
    ],
    'worksheet': [
        ('Завдання різного типу', r'завданн\w*|вправ\w*|запитанн\w*'),
        ('Завдання різного рівня складності', r'рівн\w*\s+складност\w*|базов\w*\s+рів\w*|поглиблен\w*|ускладнен\w*'),
        ('Поля для відповідей', r'_{3,}|\.{4,}|відповід\w*\s*[:—-]'),
        ('Рефлексія', r'рефлексі\w*|що\s+(?:вдалося|дізналися|було\s+складно)'),
        ('Глосарій', r'глосарі\w*|словник\s+термін\w*|словничок'),
    ],
}


def _identify(filename):
    n = filename.replace('\\', '/').split('/')[-1].lower().replace('_', ' ').replace('-', ' ')
    if any(s in n for s in ('робочий аркуш', 'робочий зошит', 'worksheet')):
        return 'worksheet'
    if any(s in n for s in ('конспект', 'посібник вчителя', 'посібник учителя',
                            'учительський посібник', 'teacher guide')):
        return 'teacher_guide'
    if n.endswith('.pptx') or any(s in n for s in ('презентац', 'слайди', 'presentation')):
        return 'presentation'
    return 'teacher_guide' if n.endswith('.docx') else 'presentation'


def _ratio(w, h):
    return bool(h) and abs(float(w) / float(h) - 16 / 9) <= 0.025


def _doc_text(doc):
    texts = [p.text for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            texts.extend(cell.text for cell in row.cells)
    return '\n'.join(texts)


def _fonts(doc):
    """Перевірка визначених розмірів у звичайному тексті та таблицях."""
    inspected = 0
    bad = 0
    examples = []
    unknown = 0
    paragraphs = list(doc.paragraphs)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                paragraphs.extend(cell.paragraphs)
    for p in paragraphs:
        for run in p.runs:
            if not run.text.strip():
                continue
            size = run.font.size
            if size is None and run.style is not None:
                size = run.style.font.size
            if size is None and p.style is not None:
                size = p.style.font.size
            if size is None:
                try:
                    size = doc.styles['Normal'].font.size
                except KeyError:
                    pass
            if size is None:
                unknown += 1
                continue
            inspected += 1
            if abs(size.pt - 14) > 0.1:
                bad += 1
                if len(examples) < 3:
                    examples.append(f'{size.pt:g} пт («{run.text[:35]}»)')
    return inspected, bad, unknown, examples


def _item(subject, grade, lesson, component, filename, criterion, requirement,
          actual, shortage, status, detail=''):
    return {
        'Предмет': subject,
        'Клас': grade,
        'Урок': lesson,
        'Компонент': COMPONENTS[component],
        'Файл': filename,
        'Критерій ТЗ': criterion,
        'Вимога ТЗ': requirement,
        'Фактично': actual,
        'Не вистачає': shortage,
        'Результат': status,
        'Пояснення': detail,
    }


def _min_check(put, criterion, requirement, count, minimum, unit):
    if count is None:
        put(criterion, requirement, 'Не визначено', 'Не визначено',
            'Не перевірено', f'Точну кількість {unit} не встановлено.')
        return
    gap = max(0, minimum - count)
    put(criterion, requirement, f'{count} {unit}', f'{gap} {unit}',
        'Не відповідає' if gap else 'Відповідає',
        f'Для автоматичного висновку взято верхнє значення мінімального діапазону: {minimum}.')


def _check_file(filename, raw, component, lesson, subject, grade):
    ext = '.' + filename.rsplit('.', 1)[-1].lower() if '.' in filename else ''
    out = []

    def put(name, requirement, actual, gap, status, explanation=''):
        out.append(_item(subject, grade, lesson, component, filename, name,
                         requirement, actual, gap, status, explanation))

    allowed = {'teacher_guide': ('.docx',), 'worksheet': ('.docx',),
               'presentation': ('.pdf', '.pptx')}[component]
    put('Формат', ' або '.join(x.lstrip('.').upper() for x in allowed),
        ext.lstrip('.').upper() or 'Невідомо', '—',
        'Відповідає' if ext in allowed else 'Не відповідає')
    text, count, slides_16_9, visual_slides = '', None, None, None
    if ext == '.docx':
        doc = Document(BytesIO(raw))
        text = _doc_text(doc)
        if component in ('teacher_guide', 'worksheet'):
            checked, bad, unknown, examples = _fonts(doc)
            if bad:
                result = 'Не відповідає'
            elif unknown or not checked:
                result = 'Не перевірено повністю'
            else:
                result = 'Відповідає за перевіреними фрагментами'
            put('Шрифт', '14 пт', f'{checked} перевірено; {bad} не 14 пт; '
                f'{unknown} невизначено', f'{bad} відхилень', result,
                '; '.join(examples) or 'Заголовки, колонтитули й тема Word можуть вимагати додаткової перевірки.')
        try:
            extent = count_document_extent(filename, raw, tz_count_extent)
            count = extent.get('count')
            if count is not None:
                count = int(count)
            if extent.get('note'):
                put('Метод підрахунку', 'Достовірний обсяг',
                    extent.get('method', '—'), '—', 'Примітка', str(extent['note']))
        except Exception as exc:
            put('Підрахунок сторінок', 'Встановити обсяг', 'Не встановлено', '—',
                'Не перевірено', f'{type(exc).__name__}: {exc}')
    elif ext == '.pdf':
        with pymupdf.open(stream=raw, filetype='pdf') as pdf:
            count = len(pdf)
            text = '\n'.join(p.get_text('text') for p in pdf)
            if component == 'presentation':
                slides_16_9 = sum(_ratio(p.rect.width, p.rect.height) for p in pdf)
                # Ознаки: вбудовані зображення або векторні рисунки.
                visual_slides = sum(bool(p.get_images(full=False) or p.get_drawings()) for p in pdf)
    elif ext == '.pptx':
        prs = Presentation(BytesIO(raw))
        count = len(prs.slides)
        text = '\n'.join(shape.text for slide in prs.slides for shape in slide.shapes
                         if shape.has_text_frame)
        slides_16_9 = count if _ratio(prs.slide_width, prs.slide_height) else 0
        visual_slides = sum(any(
            s.shape_type in (MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.CHART,
                             MSO_SHAPE_TYPE.GROUP, MSO_SHAPE_TYPE.FREEFORM)
            or s.has_table or s.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE
            for s in slide.shapes
        ) for slide in prs.slides)

    if component in ('teacher_guide', 'worksheet') and ext != '.docx':
        put('Шрифт', '14 пт у Word', 'Файл не DOCX', '—', 'Не перевірено',
            'Розмір шрифту треба перевіряти в оригінальному Word-файлі.')

    if component == 'worksheet':
        _min_check(put, 'Обсяг на урок', 'Мінімально 1–2 сторінки', count, 2, 'сторінок')
    elif component == 'presentation':
        _min_check(put, 'Кількість слайдів на урок', 'Мінімально 10–15 слайдів', count, 15, 'слайдів')
        if ext == '.pdf':
            put('Тлумачення PDF як презентації', 'PDF презентації',
                f'{count} сторінок PDF', '—', 'Умовно',
                'Для підрахунку прийнято 1 сторінка PDF = 1 слайд. Підтвердити, що це експорт презентації.')
        if slides_16_9 is not None and count is not None:
            bad_ratio = count - slides_16_9
            put('Співвідношення сторін', '16:9',
                f'{slides_16_9} із {count} слайдів/сторінок мають 16:9',
                f'{bad_ratio} не 16:9', 'Відповідає' if bad_ratio == 0 and count > 0 else 'Не відповідає')
        else:
            put('Співвідношення сторін', '16:9', 'Не визначено', '—', 'Не перевірено')
        if visual_slides is not None and count is not None:
            put('Візуалізація ключових моментів уроку', 'Наявна візуалізація ключових моментів',
                f'Візуальні об’єкти виявлено на {visual_slides} із {count} слайдів',
                '—', 'Потребує змістової перевірки',
                'Кількість графічних елементів не підтверджує, що вони ілюструють саме ключові моменти уроку.')
        put('Призначення', 'Підтримка синхронного заняття або відеоуроку',
            'Не може бути встановлено лише з кількості слайдів', '—',
            'Потребує змістової перевірки')
    else:
        put('Обсяг конспектів', 'Не менше 130–150 сторінок на чверть; виняток для малогодинних курсів',
            f'{count} сторінок цього файлу' if count is not None else 'Не встановлено',
            '—', 'Не перевірено (показник за чверть)',
            'За домовленістю перевірку повного комплекту за чверть тимчасово вимкнено.')

    if component in SIGNS:
        found_elements = 0
        for name, pattern in SIGNS[component]:
            hits = list(re.finditer(pattern, text, flags=re.I))
            found_elements += bool(hits)
            example = (text[max(0, hits[0].start()-35):hits[0].end()+60].replace('\n', ' ').strip()
                       if hits else '')
            put('Зміст: ' + name, 'Наявність змістового елемента',
                f'{len(hits)} текстових ознак', '—',
                'Ознаку виявлено — перевірити зміст' if hits else 'Не підтверджено автоматично',
                ('Фрагмент: ' + example) if hits else
                'Відсутність збігу слів не доводить відсутності елемента; можливе інше формулювання або зображення.')
        total_elements = len(SIGNS[component])
        put('Підсумок змістових ознак',
            f'Перевірити всі {total_elements} заявлених змістових елементів',
            f'{found_elements} із {total_elements} мають текстові ознаки',
            f'{total_elements - found_elements} елементів не підтверджено',
            'Попередній підрахунок — не експертний висновок',
            'Позитивний збіг слів не доводить повноту змісту; негативний — відсутність елемента.')
        if component == 'teacher_guide':
            put('Призначення', 'Методичне забезпечення роботи вчителя',
                'Визначається за змістом конспекту', '—', 'Потребує змістової перевірки')
        else:
            put('Призначення', 'Самостійна робота учня/учениці',
                'Визначається за змістом завдань', '—', 'Потребує змістової перевірки')
    return out


def _csv_bytes(rows):
    stream = StringIO()
    writer = csv.DictWriter(stream, fieldnames=list(rows[0]), delimiter=';', extrasaction='ignore')
    writer.writeheader()
    writer.writerows(rows)
    return stream.getvalue().encode('utf-8-sig')


def render_tot_tz_review():
    st.title('Перевірка ТЗ для ТОТ')
    st.caption('Пункт 3.2 — три компоненти комплекту до уроку')
    st.info('Завантажте пакет файлів і натисніть «Перевірити». На виході — одна таблиця: '
            'вимога ТЗ, фактичне значення, нестача, результат. '
            'Там, де наявність або якість змісту не можна довести підрахунком, '
            'це прямо позначено. Google Sheets не змінюється.')

    subject = st.text_input('Навчальний предмет', key='tot_subject')
    grade = st.selectbox('Клас', list(range(5, 13)), key='tot_grade')
    uploads = st.file_uploader('Завантажте пакет конспектів, робочих аркушів і презентацій',
                               type=['docx', 'pdf', 'pptx'], accept_multiple_files=True,
                               key='tot_uploads')
    entries = []
    for f in uploads or []:
        digest = hashlib.sha256(f.name.encode('utf-8') + f.getvalue()).hexdigest()[:16]
        default = _identify(f.name)
        left, right = st.columns([3, 1])
        with left:
            component = st.selectbox(f.name, list(COMPONENTS),
                                     format_func=lambda x: COMPONENTS[x],
                                     index=list(COMPONENTS).index(default), key='tot_component_' + digest)
        with right:
            lesson = st.number_input('Урок — ' + f.name, min_value=1, max_value=999,
                                     value=1, step=1, key='tot_lesson_' + digest)
        entries.append((f, component, int(lesson)))

    if st.button('Перевірити відповідність ТЗ', disabled=not entries,
                 type='primary', key='tot_run'):
        rows, errors = [], []
        for f, component, lesson in entries:
            try:
                rows.extend(_check_file(f.name, f.getvalue(), component,
                                        lesson, subject.strip(), grade))
            except Exception as exc:
                errors.append(f'{f.name}: {type(exc).__name__}: {exc}')
        coverage = defaultdict(set)
        for _, component, lesson in entries:
            coverage[lesson].add(component)
        for lesson, components in sorted(coverage.items()):
            for component in COMPONENTS:
                if component not in components:
                    rows.append(_item(subject.strip(), grade, lesson, component, '—',
                                      'Наявність компонента в комплекті', '1 компонент',
                                      '0', '1 компонент', 'Не відповідає',
                                      'Файл відповідного компонента не завантажено.'))
        st.session_state['tot_results_v2'] = (rows, errors)

    saved = st.session_state.get('tot_results_v2')
    if not saved:
        return
    rows, errors = saved
    st.subheader('Таблиця перевірки відповідності ТЗ 3.2')
    for error in errors:
        st.error(error)
    if not rows:
        st.warning('Немає результатів для відображення.')
        return
    st.dataframe(rows, use_container_width=True, hide_index=True,
                 column_config={'Пояснення': st.column_config.TextColumn(width='large')})
    summary = Counter(r['Результат'] for r in rows)
    st.caption('Перевірок: ' + str(len(rows)) + ' · Не відповідає: ' +
               str(summary['Не відповідає']) + ' · Решта містить підтверджені '
               'технічні параметри або явно позначені обмеження перевірки.')
    st.download_button('Завантажити всю таблицю перевірки (CSV)',
                       data=_csv_bytes(rows), file_name='perevirka_tz_tot_3_2.csv',
                       mime='text/csv', key='tot_download_csv')
