"""Окремий модуль перевірки пункту 3.2 ТЗ для ТОТ.

Без Gemini, Google Drive та Google Sheets. Змістові висновки — лише індикатори
наявності елементів, які потребують підтвердження експертом.
"""
import hashlib
import re
from collections import defaultdict
from io import BytesIO

import pymupdf
import streamlit as st
from docx import Document
from pptx import Presentation

from docx_page_counter import count_document_extent
from tz_checks import count_extent as tz_count_extent


COMPONENTS = {
    'teacher_guide': 'Компонент 1. Конспект для вчителя',
    'worksheet': 'Компонент 2. Робочий аркуш учнівства',
    'presentation': 'Компонент 3. Презентація',
}

CONTENT_SIGNS = {
    'teacher_guide': [
        ('Мета уроку', r'\bмет[а-и]\b|\bметою\b'),
        ('Очікувані результати', r'очікуван\w*\s+результат\w*|результат\w*\s+навчання'),
        ('Теоретичне ядро', r'теоретич\w*|понятт\w*|основн\w*\s+термін\w*'),
        ('Покроковий дизайн уроку', r'етап\w*\s+уроку|хід\s+уроку|послідовн\w*\s+ді\w*'),
        ('Рекомендовані джерела та ресурси', r'джерел\w*|ресурс\w*|https?://'),
        ('Методичні акценти', r'методич\w*|рекомендац\w*\s+вчител'),
        ('Система оцінювання', r'оцінюван\w*|критері\w*\s+оцін'),
        ('Диференціація', r'диференціаці\w*|різн\w*\s+рівн\w*\s+складност'),
        ('Рефлексія', r'рефлексі\w*|самооцінюван\w*|підсумков\w*\s+запитан'),
        ('Додатки: ключі, тексти, посилання', r'додат\w*|ключ\w*\s+відповід\w*|https?://'),
    ],
    'worksheet': [
        ('Завдання різного типу', r'завданн\w*|вправ\w*'),
        ('Завдання різного рівня складності', r'рівн\w*\s+складност\w*|базов\w*\s+рів\w*|поглиблен\w*'),
        ('Поля для відповідей', r'_{3,}|\.{4,}|відповід\w*\s*[:—-]'),
        ('Рефлексія', r'рефлексі\w*|що\s+вдалос\w*|що\s+дізнал'),
        ('Глосарій', r'глосарі\w*|словник\s+термін\w*'),
    ],
    'presentation': [
        ('Візуалізація ключових моментів', None),
        ('Підтримка синхронного заняття або відеоуроку', None),
    ],
}


def _identify(filename):
    name = filename.lower().replace('_', ' ').replace('-', ' ')
    if any(s in name for s in ('робочий аркуш', 'робочий зошит', 'worksheet')):
        return 'worksheet'
    if any(s in name for s in ('конспект', 'посібник вчителя', 'посібник учителя',
                                'учительський посібник', 'teacher guide')):
        return 'teacher_guide'
    if filename.lower().endswith('.pptx') or any(s in name for s in ('презентац', 'слайди', 'presentation')):
        return 'presentation'
    return 'teacher_guide' if filename.lower().endswith('.docx') else 'presentation'


def _ratio(w, h):
    if not h:
        return False
    return abs(w / h - 16 / 9) <= 0.025  # технологічний допуск за співвідношенням


def _doc_text(doc):
    parts = [p.text for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            parts.extend(cell.text for cell in row.cells)
    return '\n'.join(parts)


def _doc_font(doc):
    """Не видаємо невизначений шрифт за порушення: враховуємо базовий стиль."""
    inspected = explicit_mismatch = 0
    examples = []
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            if not run.text.strip():
                continue
            size = run.font.size
            if size is None and run.style is not None:
                size = run.style.font.size
            if size is None and paragraph.style is not None:
                size = paragraph.style.font.size
            if size is None:
                try:
                    size = doc.styles['Normal'].font.size
                except KeyError:
                    size = None
            if size is None:
                continue
            inspected += 1
            if abs(size.pt - 14) > 0.1:
                explicit_mismatch += 1
                if len(examples) < 3:
                    examples.append(f'{size.pt:g} пт: {run.text[:45]}')
    if explicit_mismatch:
        return 'Не відповідає (виявлені фрагменти)', f'Фрагментів з іншим шрифтом: {explicit_mismatch}; приклади: ' + '; '.join(examples)
    if inspected:
        return 'Потребує перевірки', f'У {inspected} текстових фрагментах визначено 14 пт; повна перевірка всіх стилів, таблиць і колонтитулів не виконувалася.'
    return 'Не встановлено', 'Шрифт може успадковуватися з теми або інших стилів; автоматично не підтверджено.'


def _check_file(filename, raw, component, lesson):
    ext = '.' + filename.rsplit('.', 1)[-1].lower()
    record = {'Файл': filename, 'Урок': lesson, 'Компонент': COMPONENTS[component],
              'Формат': ext[1:].upper(), 'Обсяг': None, 'Одиниця': '',
              'Перевірки': [], 'Змістові ознаки': []}

    def add(name, status, evidence):
        record['Перевірки'].append({'Критерій': name, 'Статус': status, 'Пояснення': evidence})

    allowed = { 'teacher_guide': ('.docx',), 'worksheet': ('.docx',),
                'presentation': ('.pdf', '.pptx')}[component]
    add('Формат файлу', 'Відповідає' if ext in allowed else 'Не відповідає',
        f'Вимога: {", ".join(allowed)}; отримано {ext}')

    text = ''
    if ext == '.docx':
        doc = Document(BytesIO(raw))
        text = _doc_text(doc)
        status, note = _doc_font(doc)
        if component in ('teacher_guide', 'worksheet'):
            add('Шрифт 14 пт', status, note)
        try:
            extent = count_document_extent(filename, raw, tz_count_extent)
            count = extent.get('count')
            record['Обсяг'] = int(count) if count is not None else None
            record['Одиниця'] = 'сторінок'
            if extent.get('note'):
                add('Точність підрахунку', 'Потребує перевірки', extent['note'])
        except Exception as exc:
            add('Обсяг', 'Не встановлено', f'Помилка підрахунку DOCX: {type(exc).__name__}: {exc}')
    elif ext == '.pdf':
        with pymupdf.open(stream=raw, filetype='pdf') as pdf:
            record['Обсяг'] = len(pdf)
            record['Одиниця'] = 'сторінок PDF'
            text = '\n'.join(page.get_text('text') for page in pdf)
            if component == 'presentation':
                if not pdf:
                    add('Співвідношення 16:9', 'Не встановлено', 'PDF порожній')
                else:
                    good = sum(_ratio(p.rect.width, p.rect.height) for p in pdf)
                    add('Співвідношення 16:9', 'Відповідає' if good == len(pdf) else 'Не відповідає',
                        f'Сторінок зі співвідношенням 16:9: {good}/{len(pdf)}')
                add('Кількість слайдів PDF', 'Потребує перевірки',
                    'Прийнято умовно 1 сторінка PDF = 1 слайд; необхідно підтвердити, що PDF є експортом презентації.')
    elif ext == '.pptx':
        prs = Presentation(BytesIO(raw))
        record['Обсяг'] = len(prs.slides)
        record['Одиниця'] = 'слайдів'
        text = '\n'.join(shape.text for slide in prs.slides for shape in slide.shapes if shape.has_text_frame)
        if component == 'presentation':
            good = _ratio(prs.slide_width, prs.slide_height)
            add('Співвідношення 16:9', 'Відповідає' if good else 'Не відповідає',
                f'Розміри слайда: {prs.slide_width / 914400:.2f} × {prs.slide_height / 914400:.2f} дюйма')

    count = record['Обсяг']
    if component == 'presentation':
        if count is None:
            add('Мінімально 10–15 слайдів на урок', 'Не встановлено', 'Кількість слайдів не встановлено')
        elif count < 10:
            add('Мінімально 10–15 слайдів на урок', 'Не відповідає', f'{count}; нижче нижньої межі 10')
        elif count < 15:
            add('Мінімально 10–15 слайдів на урок', 'Потребує уточнення', f'{count}; у межах 10–14, норматив має діапазон 10–15')
        else:
            add('Мінімально 10–15 слайдів на урок', 'Відповідає', f'{count} слайдів; не менше 15')
    elif component == 'worksheet':
        if count is None:
            add('Мінімально 1–2 сторінки на урок', 'Не встановлено', 'Кількість сторінок невідома')
        elif count < 1:
            add('Мінімально 1–2 сторінки на урок', 'Не відповідає', f'{count} сторінок')
        elif count == 1:
            add('Мінімально 1–2 сторінки на урок', 'Потребує уточнення', '1 сторінка; нижній орієнтир діапазону 1–2')
        else:
            add('Мінімально 1–2 сторінки на урок', 'Відповідає', f'{count} сторінок; не менше 2')
    else:
        add('Не менше 130–150 сторінок на чверть', 'Перевіряється за комплектом',
            'Вимога стосується конспектів за чверть, а не окремого файлу уроку; малогодинні курси є винятком.')

    for name, pattern in CONTENT_SIGNS[component]:
        if pattern is None:
            record['Змістові ознаки'].append({'Елемент': name, 'Статус': 'Потребує експертної перевірки',
                                             'Пояснення': 'Потрібна оцінка візуального/педагогічного змісту; сама наявність слайдів її не доводить.'})
        else:
            found = bool(re.search(pattern, text, flags=re.I))
            record['Змістові ознаки'].append({
                'Елемент': name,
                'Статус': 'Є текстова ознака — перевірити' if found else 'Ознаку не знайдено — перевірити',
                'Пояснення': 'Пошук слів у доступному тексті; не встановлює якість або фактичну відсутність елемента.'})
    return record


def _report(records, subject, grade, quarter, all_quarter, special_course):
    lines = ['# Перевірка ТЗ для ТОТ — пункт 3.2', f'**Предмет:** {subject or "Не зазначено"}',
             f'**Клас:** {grade}', f'**Чверть:** {quarter}',
             '**Метод:** локальна технічна перевірка без Gemini. Змістові ознаки потребують оцінки експерта.', '']
    for r in records:
        lines += [f'## {r["Файл"]}', f'Урок: {r["Урок"]}. {r["Компонент"]}.',
                  f'Обсяг: {r["Обсяг"] if r["Обсяг"] is not None else "Не встановлено"} {r["Одиниця"]}',
                  '### Технічні вимоги']
        for x in r['Перевірки']:
            lines.append(f'- **{x["Критерій"]}: {x["Статус"]}.** {x["Пояснення"]}')
        lines.append('### Змістові елементи')
        for x in r['Змістові ознаки']:
            lines.append(f'- **{x["Елемент"]}: {x["Статус"]}.** {x["Пояснення"]}')
        lines.append('')
    guides = [r for r in records if r['Компонент'] == COMPONENTS['teacher_guide']]
    counted = [r['Обсяг'] for r in guides if r['Формат'] == 'DOCX' and r['Обсяг'] is not None]
    lines += ['## Перевірка квартального обсягу конспектів']
    if special_course:
        lines.append('Курс визначено як малогодинний: загальний норматив потребує окремого погодження для цього курсу.')
    elif not all_quarter:
        lines.append('Повний комплект за чверть не підтверджений. Не можна оцінювати норму 130–150 сторінок за неповним пакетом.')
    elif len(counted) != len(guides) or not guides:
        lines.append('Неможливо підсумувати: відсутні конспекти або точний обсяг окремих файлів.')
    else:
        total = sum(counted)
        lines.append(f'Сума сторінок завантажених конспектів: {total}.')
        if total < 130:
            lines.append('Менше 130 сторінок — нижче мінімального орієнтира пункту 3.2.')
        elif total < 150:
            lines.append('130–149 сторінок — у межах діапазону 130–150; точна вимога залежить від курсу.')
        else:
            lines.append('Не менше 150 сторінок — числовий орієнтир виконано (за умови повноти чверті).')
    lines += ['', '**Примітка:** це автоматизована попередня перевірка, не остаточний експертний висновок.']
    return '\n'.join(lines)


def render_tot_tz_review():
    st.title('Перевірка ТЗ для ТОТ')
    st.caption('Окремий модуль · пункт 3.2 «Три компоненти комплекту до уроку»')
    st.info('Технічні параметри перевіряються автоматично. Змістові елементи визначаються за текстовими ознаками і потребують підтвердження фахівця. Дані Google Sheets не змінюються.')
    with st.expander('Вимоги пункту 3.2', expanded=False):
        st.markdown('**Конспект для вчителя:** Word, шрифт 14 пт, 130–150 сторінок на чверть (окрім малогодинних курсів); мета, результати, теорія, хід уроку, джерела, методичні акценти, оцінювання, диференціація, рефлексія, додатки.')
        st.markdown('**Робочий аркуш:** Word, шрифт 14 пт, мінімально 1–2 сторінки на урок; завдання різних типів та рівнів, поля для відповідей, рефлексія, глосарій.')
        st.markdown('**Презентація:** PDF або PPTX, 16:9, мінімально 10–15 слайдів на урок; візуалізація змісту та підтримка синхронного заняття / відеоуроку.')

    subject = st.text_input('Навчальний предмет', key='tot_subject')
    grade = st.selectbox('Клас', list(range(5, 13)), key='tot_grade')
    quarter = st.selectbox('Чверть', ['Не зазначено', 'I', 'II', 'III', 'IV'], key='tot_quarter')
    all_quarter = st.checkbox('Завантажено повний комплект конспектів за чверть', key='tot_full_quarter')
    special_course = st.checkbox('Малогодинний курс (потребує окремого нормативу обсягу)', key='tot_short_course')
    uploads = st.file_uploader('Завантажте конспекти, робочі аркуші та презентації',
                               type=['docx', 'pdf', 'pptx'], accept_multiple_files=True, key='tot_uploads')
    entries = []
    for f in uploads or []:
        digest = hashlib.sha256(f.name.encode('utf-8') + f.getvalue()).hexdigest()[:16]
        default = _identify(f.name)
        st.markdown(f'**{f.name}**')
        component = st.selectbox('Компонент', list(COMPONENTS),
                                 format_func=lambda x: COMPONENTS[x],
                                 index=list(COMPONENTS).index(default), key='tot_component_' + digest)
        lesson = st.number_input('Номер уроку', min_value=1, max_value=999, value=1, step=1,
                                 key='tot_lesson_' + digest)
        entries.append((f, component, int(lesson)))
    if st.button('Перевірити відповідність ТЗ 3.2', disabled=not entries, type='primary', key='tot_run'):
        results, errors = [], []
        for f, component, lesson in entries:
            try:
                results.append(_check_file(f.name, f.getvalue(), component, lesson))
            except Exception as exc:
                errors.append(f'{f.name}: {type(exc).__name__}: {exc}')
        st.session_state['tot_results'] = (results, errors, subject, grade, quarter, all_quarter, special_course)

    saved = st.session_state.get('tot_results')
    if not saved:
        return
    records, errors, rsubject, rgrade, rquarter, rall, rspecial = saved
    st.subheader('Результати перевірки')
    for err in errors:
        st.error(err)
    coverage = defaultdict(set)
    for r in records:
        code = next(k for k, v in COMPONENTS.items() if v == r['Компонент'])
        coverage[r['Урок']].add(code)
    for lesson, included in sorted(coverage.items()):
        missing = [COMPONENTS[c] for c in COMPONENTS if c not in included]
        if missing:
            st.warning(f'Урок {lesson}: у завантаженому комплекті відсутні: {"; ".join(missing)}')
        else:
            st.success(f'Урок {lesson}: усі три компоненти завантажено')
    for r in records:
        with st.expander(f'{r["Файл"]} · {r["Компонент"]}', expanded=True):
            st.write(f'Фактичний обсяг: {r["Обсяг"] if r["Обсяг"] is not None else "Не встановлено"} {r["Одиниця"]}')
            st.markdown('**Технічна перевірка**')
            st.dataframe(r['Перевірки'], hide_index=True, use_container_width=True)
            st.markdown('**Змістові елементи (попередні ознаки)**')
            st.dataframe(r['Змістові ознаки'], hide_index=True, use_container_width=True)
    report = _report(records, rsubject, rgrade, rquarter, rall, rspecial)
    st.download_button('Завантажити звіт перевірки ТЗ для ТОТ', report.encode('utf-8-sig'),
                       file_name='perevirka_tz_dlia_tot.md', mime='text/markdown', key='tot_download')
