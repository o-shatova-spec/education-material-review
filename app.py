import csv
import re
from io import BytesIO, StringIO
from urllib.parse import urlsplit

import pymupdf
import streamlit as st
from docx import Document

import hashlib
import json
from agent import build_chunks, review_chunk
from visual_review import collect_visual_items, review_visual_item

import time

st.set_page_config(page_title='Аналіз навчальних посібників', page_icon='📚', layout='wide')

PRAVOPYS_URL = ('https://mova.gov.ua/storage/app/sites/19/2026/rishennja-komisiji/'
                '01-03/sdm-ukrayinskii-pravopis-vidannia.pdf')

# Рекомендації нижче — редакторські гіпотези, а не нормативні висновки.
RULES = [
    (r'\bприйма(?:ти|є|ють|в|ла|ли)\s+участь\b', 'Можливий русизм',
     'Розглянути «брати участь» у відповідній граматичній формі.'),
    (r'\bна\s+протязі\b', 'Контекстне слововживання',
     'Якщо йдеться про тривалість часу, використати «протягом».'),
    (r'\bу\s+відповідності\s+до\b', 'Калькована конструкція',
     'Рекомендовано «відповідно до».'),
    (r'\bпо\s+відношенню\s+до\b', 'Стилістика',
     'Розглянути «щодо», «стосовно» або «відносно» за змістом.'),
    (r'\bпо\s+причині\b', 'Калькована конструкція',
     'Розглянути «через», «з причини».'),
    (r'\bявля(?:є|ють)ться\b', 'Можливий русизм',
     'Перевірити можливість заміни на «є» або «становлять».'),
    (r'\bв\s+кінцевому\s+рахунку\b', 'Калькована конструкція',
     'Розглянути «зрештою», «у підсумку».'),
    (r'\bслідуюч(?:ий|а|е|і|ого|ому)\b', 'Контекстне слововживання',
     'Якщо йдеться про порядок, розглянути «наступний».'),
    (r'\bданий\s+(?:матеріал|розділ|посібник|параграф)\b', 'Стилістика',
     'Розглянути заміну «даний» на «цей», якщо немає спеціального значення.'),
    (r'\bне\s+дивлячись\s+на\b', 'Контекстне слововживання',
     'Якщо йдеться про допуст, розглянути «незважаючи на».'),
    (r'\bпривести\s+приклад\b', 'Стилістика',
     'У навчальному тексті рекомендовано «навести приклад».'),
    (r'\bзгідно\s+наказу\b', 'Граматичне керування',
     'Перевірити керування: «згідно з наказом».'),
    (r'\bвірна\s+відповідь\b', 'Контекстне слововживання',
     'У значенні правильної відповіді рекомендовано «правильна відповідь».'),
]

# Англіцизм != помилка. Прапорець лише для редакторської оцінки доречності.
ENGLISH_TERMS = {
    'фідбек': 'зворотний зв’язок',
    'дедлайн': 'кінцевий термін',
    'чекліст': 'контрольний список',
    'апдейт': 'оновлення',
    'воркшоп': 'практичний семінар / майстерня',
    'скіл': 'навичка',
    'кейс': 'приклад / ситуація / випадок (залежно від контексту)',
    'контент': 'зміст / матеріали (якщо доречно)',
}

# Домен є індикатором для перевірки, але не доказом походження автора.
RU_PLATFORM_HOSTS = {'vk.com', 'vk.ru', 'ok.ru', 'yandex.ru', 'mail.ru', 'rutube.ru'}
URL_RE = re.compile(r'(?i)\b(?:https?://|www\.)[^\s<>"«»]+')
WORD_RE = re.compile(r"[^\W\d_]+(?:[-’'][^\W\d_]+)*", re.UNICODE)


def add_finding(findings, location, category, fragment, advice, evidence='Евристичне правило'):
    findings.append({
        'Місце': location,
        'Категорія': category,
        'Фрагмент': fragment[:350],
        'Рекомендація': advice,
        'Підстава / метод': evidence,
        'Статус': 'Потребує перевірки фахівцем',
    })


def extract_document(file):
    blocks = []
    links = []
    data = file.getvalue()

    if file.name.lower().endswith(".pdf"):
        with pymupdf.open(
            stream=data,
            filetype="pdf"
        ) as pdf:
            for page_no, page in enumerate(pdf, 1):
                text = page.get_text("text")
                if text.strip():
                    blocks.append(
                        (f"Сторінка PDF {page_no}", text)
                    )

                for link in page.get_links():
                    url = link.get("uri")
                    if url:
                        links.append(
                            (f"Сторінка PDF {page_no}", url)
                        )

    elif file.name.lower().endswith(".docx"):
        doc = Document(BytesIO(data))

        for index, paragraph in enumerate(doc.paragraphs, 1):
            if paragraph.text.strip():
                blocks.append(
                    (f"Абзац {index}", paragraph.text)
                )

        for t_no, table in enumerate(doc.tables, 1):
            for r_no, row in enumerate(table.rows, 1):
                for c_no, cell in enumerate(row.cells, 1):
                    if cell.text.strip():
                        location = (
                            f"Таблиця {t_no}, рядок {r_no}, "
                            f"комірка {c_no}"
                        )
                        blocks.append((location, cell.text))

        # Зовнішні гіперпосилання Word
        for rel in doc.part.rels.values():
            if rel.is_external and "hyperlink" in rel.reltype:
                links.append(
                    ("Гіперпосилання DOCX", str(rel.target_ref))
                )

    return blocks, links

def analyze_source(url, location, findings, seen):
    url = url.strip().rstrip('.,;:!?)]}»')
    if not url or url in seen:
        return
    seen.add(url)
    normalized = url if url.startswith(('http://', 'https://')) else 'https://' + url
    try:
        host = (urlsplit(normalized).hostname or '').lower().rstrip('.')
    except ValueError:
        return
    if not host:
        return
    if host.endswith('.ru') or host.endswith('.рф') or host in RU_PLATFORM_HOSTS:
        add_finding(
            findings, location, 'Джерело: потребує перевірки', url,
            'Перевірити власника, автора, бібліографічні дані, актуальність та допустимість використання джерела. Домен сам собою не доводить походження автора.',
            'Домен / відома вебплатформа; НЕ висновок про походження',
        )



# МОДУЛЬ ЛОГІКО-СЕМАНТИЧНОЇ ПЕРЕВІРКИ

SEMANTIC_RULES = [
    {
        "pattern": (
            r"\bтемператур\w*\b.{0,65}"
            r"\bлінійк\w*\b"
        ),
        "issue": "Можлива поняттєва невідповідність",
        "advice": (
            "Перевірити, чи не стверджується, "
            "що температуру вимірюють лінійкою. "
            "Для вимірювання температури "
            "використовують термометр."
        ),
    },
    {
        "pattern": (
            r"\bдеревин\w*\b.{0,55}"
            r"\bметал(?:ом|евим|евою|еві)\b"
        ),
        "issue": "Можлива наукова помилка",
        "advice": (
            "Перевірити класифікацію матеріалу. "
            "Деревина не належить до металів."
        ),
    },
]


def analyze_semantics(text, location, findings):
    sentences = re.split(
        r"(?<=[.!?])\s+",
        text.replace("\n", " ")
    )

    for sentence in sentences:
        for rule in SEMANTIC_RULES:
            if re.search(
                rule["pattern"],
                sentence,
                flags=re.IGNORECASE
            ):
                add_finding(
                    findings,
                    location,
                    rule["issue"],
                    sentence[:350],
                    rule["advice"],
                    "Попередня контекстна перевірка"
                )

def analyze(blocks, links):
    findings = []
    seen_urls = set()
    total_chars = 0
    for location, text in blocks:
        total_chars += len(text)
        analyze_semantics(text, location, findings)
        for pattern, category, advice in RULES:
            for match in re.finditer(pattern, text, flags=re.IGNORECASE):
                a, b = max(0, match.start()-55), min(len(text), match.end()+55)
                add_finding(findings, location, category, text[a:b].replace('\n', ' '), advice)

        for term, alternative in ENGLISH_TERMS.items():
            pattern = rf'(?<!\w){re.escape(term)}(?!\w)'
            for match in re.finditer(pattern, text, flags=re.IGNORECASE):
                a, b = max(0, match.start()-40), min(len(text), match.end()+40)
                add_finding(findings, location, 'Англіцизм: оцінити доречність',
                            text[a:b].replace('\n', ' '),
                            f'Перевірити, чи точніше за контекстом: «{alternative}». Не замінювати усталені наукові терміни автоматично.')

        for m in re.finditer(r'[ \t]{2,}', text):
            add_finding(findings, location, 'Оформлення',
                        text[max(0, m.start()-25):m.end()+25].replace('\n', ' '),
                        'Перевірити надлишкові пробіли.')
        for m in URL_RE.finditer(text):
            analyze_source(m.group(), location, findings, seen_urls)

        # Лише індикатор складності; не офіційна вікова норма.
        for sentence in re.split(r'(?<=[.!?])\s+', text.replace('\n', ' ')):
            if len(WORD_RE.findall(sentence)) > 35:
                add_finding(findings, location, 'Вікова доступність: довге речення',
                            sentence[:280], 'Перевірити зрозумілість для обраного класу; за потреби спростити.',
                            'Евристика: понад 35 слів; не нормативний поріг')

    for location, url in links:
        analyze_source(url, location, findings, seen_urls)
    return findings, total_chars


def csv_bytes(findings):
    out = StringIO()
    writer = csv.DictWriter(out, fieldnames=list(findings[0]), delimiter=';')
    writer.writeheader()
    writer.writerows(findings)
    return out.getvalue().encode('utf-8-sig')


st.title('Аналіз навчальних посібників')
st.caption('Прототип: мовні конструкції, англіцизми, джерела та попередня вікова доступність')
st.warning('Використовуйте лише відкриті або спеціально підготовлені матеріали. Не завантажуйте конфіденційні документи УІРО.')
st.markdown(f'Нормативне джерело: [Український правопис (2026)]({PRAVOPYS_URL}). PDF є джерелом норм, але не автоматичним коректором.')

st.header('1. Відомості про посібник')
name = st.text_input('Назва посібника')
subject = st.text_input('Навчальний предмет')
grade = st.selectbox('Клас', list(range(5, 13)))
kind = st.selectbox('Тип', ['Навчальний посібник', 'Навчально-методичний посібник', 'Комплект матеріалів', 'Окремий урок'])

st.header('2. Документ')
file = st.file_uploader('PDF або DOCX', type=['pdf', 'docx'])
if file and st.button('Перевірити матеріал', type='primary'):
    try:
        blocks, hyperlinks = extract_document(file)
        findings, chars = analyze(blocks, hyperlinks)
        st.header('3. Результати')
        st.write(f'**{name or file.name}** · {subject or "Предмет не зазначено"} · {grade} клас · {kind}')
        a, b, c = st.columns(3)
        a.metric('Символів', chars)
        b.metric('Текстових блоків', len(blocks))
        c.metric('Зауважень для перевірки', len(findings))
        if not blocks:
            st.warning('Текст не витягнуто. Можливо, PDF містить скановані сторінки.')
        if findings:
            categories = sorted({item['Категорія'] for item in findings})
            selected = st.multiselect('Категорії', categories, default=categories)
            st.dataframe([f for f in findings if f['Категорія'] in selected],
                         use_container_width=True, hide_index=True)
            st.download_button('Завантажити повний реєстр (CSV)', csv_bytes(findings),
                               file_name='review_findings.csv', mime='text/csv')
        elif blocks:
            st.info('За наявними евристичними правилами сигналів не знайдено. Це не означає, що помилок немає.')
        st.caption('Домен .ru / .рф позначається для ручної перевірки, а не автоматично визнається забороненим. DOI та назви видавців потребують окремого бібліографічного аналізу. Наукова достовірність цим прототипом не встановлюється.')
    except Exception as exc:
        st.error(f"Помилка оброблення документа: {type(exc).__name__}: {exc}")
        st.exception(exc)


# ==========================================
# ШІ-АГЕНТ ЕКСПЕРТИЗИ НАВЧАЛЬНИХ ПОСІБНИКІВ
# ==========================================


# ==========================================
# ПОВНА АВТОМАТИЧНА ЕКСПЕРТИЗА ПОСІБНИКА
# ==========================================

st.divider()
st.header("4. Повна експертиза посібника")

if "ai_review" not in st.session_state:
    st.session_state.ai_review = None

if file is not None:

    document_id = hashlib.sha256(
        file.getvalue()
    ).hexdigest()

    review = st.session_state.ai_review

    # Новий документ або змінені параметри
    if review and (
        review["document_id"] != document_id
        or review["subject"] != subject
        or review["grade"] != grade
    ):
        st.session_state.ai_review = None
        review = None

    if st.button(
        "Розпочати / продовжити повну експертизу",
        type="primary"
    ):

        api_key = st.secrets.get("GEMINI_API_KEY")

        if not api_key:
            st.error(
                "Не знайдено GEMINI_API_KEY "
                "у налаштуваннях Streamlit Secrets."
            )

        else:
            try:

                if review is None:

                    blocks_ai, _ = extract_document(file)

                    chunks = build_chunks(blocks_ai)

                    review = {
                        "document_id": document_id,
                        "subject": subject,
                        "grade": grade,
                        "chunks": chunks,
                        "results": {}
                    }

                    st.session_state.ai_review = review

                chunks = review["chunks"]
                results = review["results"]

                if not chunks:
                    st.warning(
                        "У документі не знайдено "
                        "тексту для аналізу."
                    )

                else:

                    
                    start_time = time.monotonic()
                    total = len(chunks)

                    progress = st.progress(
                        len(results) / total,
                        text="Підготовка експертизи..."
                    )

                    status = st.empty()
                    elapsed = st.empty()

                    for chunk in chunks:

                        number = str(chunk["number"])

                        if number in results:
                            continue

                        status.info(
                            "Виконується аналіз навчального "
                            "матеріалу. Зачекайте на відповідь..."
                        )

                        response = review_chunk(
                            chunk,
                            review["subject"],
                            review["grade"],
                            api_key
                        )

                        results[number] = {
                            "location": chunk["location"],
                            "answer": response["answer"],
                            "model": response["model"]
                        }

                        done = len(results)
                        percent = int(done / total * 100)

                        progress.progress(
                            done / total,
                            text=f"Виконано {percent}%"
                        )

                        seconds = int(
                            time.monotonic() - start_time
                        )

                        elapsed.caption(
                            f"Час поточного запуску: "
                            f"{seconds // 60} хв "
                            f"{seconds % 60} с"
                        )

                    status.success(
                        "Усі матеріали опрацьовано."
                    )

                    st.success(
                        "Експертизу завершено!"
                    )

            except Exception as exc:

                st.error(
                    f"Не вдалося завершити аналіз: {exc}"
                )

                st.info(
                    "Успішно отримані результати "
                    "збережені в поточній сесії. "
                    "Натисніть кнопку повторно, "
                    "щоб продовжити перевірку."
                )

    review = st.session_state.ai_review

    if review:

        chunks = review["chunks"]
        results = review["results"]

        # Показуємо звіт лише після
        # опрацювання всього документа
        completed = (
            len(chunks) > 0
            and len(results) == len(chunks)
        )

        if completed:
            st.markdown("### Візуальна експертиза")
            st.caption(
                "Окремий аналіз карт, схем, графіків, ілюстрацій і макета. "
                "PDF перевіряється за зображеннями сторінок; "
                "DOCX — за вкладеними зображеннями без точної прив’язки до сторінок. "
                "Кожне зображення/сторінка — окремий запит до Gemini."
            )
            visual_results = review.setdefault("visual_results", {})
            visual_notes = review.setdefault("visual_notes", [])
            if st.button("Перевірити зображення (до 8 за запуск)", key="run_visual"):
                api_key_visual = st.secrets.get("GEMINI_API_KEY")
                if not api_key_visual:
                    st.error("Немає ключа GEMINI_API_KEY у Streamlit Secrets.")
                else:
                    try:
                        visual_items, notes = collect_visual_items(file)
                        review["visual_notes"] = notes
                        review["visual_total"] = len(visual_items)
                        todo = [i for i in visual_items if i["id"] not in visual_results]
                        if not visual_items:
                            st.info("Підтримуваних зображень для аналізу не знайдено.")
                        elif not todo:
                            st.success("Усі доступні зображення вже перевірено.")
                        else:
                            progress_vis = st.progress(0, text="Аналіз зображень…")
                            for index_vis, visual_item in enumerate(todo[:8], 1):
                                result_vis = review_visual_item(
                                    visual_item, review["subject"], review["grade"], api_key_visual
                                )
                                visual_results[visual_item["id"]] = {
                                    "location": visual_item["location"], **result_vis
                                }
                                progress_vis.progress(
                                    index_vis / min(8, len(todo)),
                                    text=f"Перевірено {len(visual_results)} із {len(visual_items)}"
                                )
                            review["visual_complete"] = (
                                len(visual_results) == len(visual_items)
                                and not any("пропущено" in n.lower() or "не підтримано" in n.lower()
                                            for n in notes)
                            )
                            if len(visual_results) < len(visual_items):
                                st.info("Для решти зображень натисніть цю кнопку повторно.")
                            else:
                                st.success("Візуальну експертизу доступних зображень завершено.")
                    except Exception as exc:
                        st.error(f"Візуальний аналіз не завершено: {exc}")
                        st.info("Уже отримані результати збережені. Можна натиснути кнопку ще раз.")

            # Групуємо відповіді за НАЗВАМИ розділів, а не за їхнім
            # порядковим номером: Gemini може додати вступні розділи.
            criteria = [
                "Логіко-семантична експертиза",
                "Наукова та фактологічна експертиза",
                "Педагогічна та методична експертиза",
                "Нормативна експертиза",
                "Антидискримінаційна експертиза",
                "Психологічна та вікова експертиза",
                "Інклюзивність та доступність",
                "Візуальна та графічна експертиза",
                "Академічна доброчесність та джерела",
                "Безпечність навчальної діяльності",
                "Цифрові та інтерактивні ресурси",
                "Підсумкова комплексна оцінка",
            ]
            grouped = {index: [] for index in range(1, 13)}
            language_parts = []
            unrecognized_parts = []

            # Підтримуємо заголовки виду:
            # ### 3. Логіко-семантична експертиза
            # **3. Логіко-семантична експертиза:**
            # 1. Логіко-семантична експертиза: текст
            section_pattern = re.compile(
                r"^\s*(?:#{1,6}\s*)?(?:\*\*)?"
                r"(?:\d{1,2}\.\s*)?"
                r"(?P<title>[^\n:]{4,130}?)"
                r"(?:\*\*)?\s*(?::\s*(?P<inline>.*))?$"
            )

            def normalize_heading(value):
                value = re.sub(r"[\*_`#]", "", value).strip()
                value = re.sub(r"\s+", " ", value)
                return value.lower().rstrip(" :.")

            heading_to_index = {
                normalize_heading(title): idx
                for idx, title in enumerate(criteria, 1)
            }
            heading_to_index.update({
                "цифрові та інтерактивні навчальні ресурси": 11,
                "академічна доброчесність та використання джерел": 9,
            })
            language_heading = "мовна експертиза"

            for number in sorted(results, key=lambda value: int(value)):
                result = results[number]
                answer = result["answer"]
                location = result["location"]
                current = None
                collected = []
                recognized_any = False

                def save_section():
                    if current is None:
                        return
                    description = "\n".join(collected).strip()
                    if current == "language":
                        language_parts.append((location, description))
                    else:
                        grouped[current].append((location, description))

                for line in answer.splitlines():
                    match = section_pattern.match(line)
                    section_id = None
                    inline_text = ""
                    if match:
                        title = normalize_heading(match.group("title"))
                        if title == language_heading:
                            section_id = "language"
                        else:
                            section_id = heading_to_index.get(title)
                        inline_text = (match.group("inline") or "").strip()

                    if section_id is not None:
                        save_section()
                        current = section_id
                        collected = [inline_text] if inline_text else []
                        recognized_any = True
                    elif current is not None:
                        collected.append(line)
                save_section()
                if not recognized_any:
                    unrecognized_parts.append((location, answer))

            def category_status(entries):
                """Консервативний статус за текстом, не нормативний висновок."""
                if not entries:
                    return "Не перевірено"
                texts = [text.lower() for _, text in entries]
                explicit_issue = re.compile(
                    r"(?<!не )виявлено (?:суттєв\w* |фактичн\w* |"
                    r"груб\w* |мовн\w* )?(?:помилк\w*|недолік|"
                    r"порушенн\w*|невідповідн\w*)|"
                    r"(?:містить|наявна|наявні) (?:помилк\w*|"
                    r"порушенн\w*|невідповідн\w*)"
                )
                if any(explicit_issue.search(text) for text in texts):
                    return "Виявлено"
                if all(
                    "не перевірено" in text or "не проведено" in text
                    for text in texts
                ):
                    return "Не перевірено"
                if any(
                    "потребує" in text or "рекомендовано перевірити" in text
                    or "не проведено" in text or "не перевірено" in text
                    for text in texts
                ):
                    return "Потребує перевірки"
                if all(
                    "не виявлено" in text or "зауважень немає" in text
                    for text in texts
                ):
                    return "Не виявлено"
                return "Потребує перевірки"

            status_icons = {
                "Виявлено": "🔴",
                "Не виявлено": "🟢",
                "Потребує перевірки": "🟠",
                "Не перевірено": "⚪",
            }
            report_parts = [
                "# Результати попередньої експертизи навчального посібника",
                f"**Назва:** {name or file.name}",
                f"**Предмет:** {review['subject']}",
                f"**Клас:** {review['grade']}",
                "*Статуси встановлено попередньо за текстом відповідей ШІ.*",
            ]

            st.subheader("Зведені результати експертизи")
            for index, title in enumerate(criteria, 1):
                entries = grouped[index]
                status_text = category_status(entries)
                if index == 8:
                    # Зображення НЕ вважаємо перевіреними лише за текстом Gemini.
                    visual_values = list(visual_results.values())
                    if not visual_values:
                        status_text = "Не перевірено"
                    elif any(v.get("status") == "Виявлено" for v in visual_values):
                        status_text = "Виявлено"
                    elif any(v.get("status") == "Потребує перевірки" for v in visual_values):
                        status_text = "Потребує перевірки"
                    elif not review.get("visual_complete"):
                        # Перевірено частину зображень: не робимо загальний позитивний висновок.
                        status_text = "Потребує перевірки"
                    elif all(v.get("status") == "Немає візуальних об’єктів"
                             for v in visual_values):
                        status_text = "Не перевірено"
                    elif all(v.get("status") in ("Не виявлено", "Немає візуальних об’єктів")
                             for v in visual_values):
                        status_text = "Не виявлено"
                    else:
                        status_text = "Потребує перевірки"
                marker = status_icons[status_text]
                report_parts.append(
                    f"## {title} — {marker} {status_text}"
                )
                with st.expander(f"{marker} {title} — {status_text}"):
                    if index == 8:
                        if not visual_results:
                            message = "Візуальну експертизу ще не запускали."
                            st.info(message)
                            report_parts.append(message)
                        else:
                            st.caption(
                                f"Візуально опрацьовано {len(visual_results)} "
                                f"із {review.get('visual_total', '?')} доступних об'єктів."
                            )
                            for visual_result in visual_results.values():
                                visual_location = visual_result.get("location", "Невідоме місце")
                                visual_status = visual_result.get("status", "Потребує перевірки")
                                visual_summary = visual_result.get("summary", "")
                                st.markdown(f"**{visual_location} — {visual_status}**")
                                st.write(visual_summary)
                                report_parts.append(
                                    f"**{visual_location} — {visual_status}**\n\n{visual_summary}"
                                )
                                for finding in visual_result.get("findings", []):
                                    issue = str(finding.get("issue", ""))
                                    recommendation = str(finding.get("recommendation", ""))
                                    object_name = str(finding.get("object", "Візуальний об'єкт"))
                                    st.markdown(
                                        f"- **{object_name}:** {issue} "
                                        f"**Рекомендація:** {recommendation}"
                                    )
                                    report_parts.append(
                                        f"- **{object_name}:** {issue}. "
                                        f"**Рекомендація:** {recommendation}"
                                    )
                        for note in review.get("visual_notes", []):
                            st.warning(note)
                            report_parts.append(f"**Обмеження:** {note}")
                    elif not entries:
                        st.write("У відповідях ШІ немає даних за цим напрямом.")
                        report_parts.append("Даних за напрямом немає.")
                    else:
                        for location, description in entries:
                            st.caption(location)
                            st.markdown(description)
                            report_parts.append(
                                f"**Місце:** {location}\n\n{description}"
                            )

            if unrecognized_parts:
                st.warning(
                    "Частину відповідей ШІ не вдалося розподілити за "
                    "критеріями. Оригінальний текст збережено нижче."
                )
                report_parts.append("## Нерозпізнані відповіді ШІ")
                with st.expander("Нерозпізнані відповіді — перевірити"):
                    for location, original in unrecognized_parts:
                        st.caption(location)
                        st.markdown(original)
                        report_parts.append(
                            f"**Місце:** {location}\n\n{original}"
                        )

            report_parts.append("## Мовна експертиза")
            with st.expander("📝 Мовна експертиза — усі сторінки"):
                if language_parts:
                    for location, description in language_parts:
                        st.caption(location)
                        st.markdown(description)
                        report_parts.append(
                            f"**Місце:** {location}\n\n{description}"
                        )
                else:
                    st.write("Результатів мовного аналізу немає.")
                    report_parts.append("Результатів мовного аналізу немає.")

            report_parts.extend([
                "---",
                "*Результат є попереднім ШІ-аналізом і потребує "
                "експертної перевірки.*",
            ])
            full_report = "\n\n".join(report_parts)

            st.download_button(
                "Завантажити повний звіт",
                data=full_report.encode("utf-8"),
                file_name="expert_review.md",
                mime="text/markdown"
            )

            st.download_button(
                "Завантажити дані експертизи (JSON)",
                data=json.dumps(
                    review,
                    ensure_ascii=False,
                    indent=2
                ),
                file_name="expert_review.json",
                mime="application/json"
            )
