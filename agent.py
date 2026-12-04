
import json
import re
import pymupdf
from functools import lru_cache
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen
from gemini_limits import wait_for_request_slot


API_URL = "https://generativelanguage.googleapis.com/v1beta/models"
MODEL = "gemini-3.1-flash-lite"
MAX_CHARS_PER_CHUNK = 6500


def load_instructions():
    """Прочитати постійну інструкцію агента поруч із цим файлом."""

    path = Path(__file__).resolve().parent / "agent_instructions.md"

    if not path.is_file():
        raise FileNotFoundError(
            "Не знайдено agent_instructions.md поруч із agent.py"
        )

    instructions = path.read_text(encoding="utf-8").strip()

    if not instructions:
        raise ValueError(
            "Файл agent_instructions.md порожній"
        )

    return instructions



# ==========================================
# НОРМАТИВНА БАЗА: УКРАЇНСЬКИЙ ПРАВОПИС 2026
# ==========================================

PRAVOPYS_FILE = (
    Path(__file__).resolve().parent
    / "sdm-ukrayinskii-pravopis-vidannia.pdf"
)


@lru_cache(maxsize=1)
def load_pravopys_pages():
    """Зчитати офіційний Правопис зі збереженням
    номерів сторінок для нормативних посилань.
    """

    if not PRAVOPYS_FILE.is_file():
        raise FileNotFoundError(
            "Не знайдено PDF Українського правопису 2026"
        )

    pages = []

    with pymupdf.open(PRAVOPYS_FILE) as pdf:
        for page_number, page in enumerate(pdf, 1):
            text = page.get_text("text").strip()

            if text:
                pages.append({
                    "page": page_number,
                    "text": text
                })

    if not pages:
        raise ValueError(
            "Не вдалося витягнути текст Правопису"
        )

    return pages




@lru_cache(maxsize=1)
def build_pravopys_index():
    """Побудувати індекс параграфів Правопису 2026.

    Зберігає номер параграфа, сторінку PDF
    і текст нормативного положення.
    """

    pages = load_pravopys_pages()

    # Пропускаємо початкові службові сторінки.
    # Межу потрібно перевірити для конкретного PDF.
    pages = [
        page for page in pages
        if page["page"] >= 15
    ]

    full_text_parts = []
    page_positions = []
    current_position = 0

    for page in pages:
        page_text = page["text"] + "\n"
        page_positions.append(
            (current_position, page["page"])
        )
        full_text_parts.append(page_text)
        current_position += len(page_text)

    full_text = "".join(full_text_parts)

    # Шукаємо заголовки параграфів на початку рядка.
    pattern = re.compile(
        r"(?m)^[ \t]*§[ \t]*(\d{1,3})[ \t]*\.?"
        r"(?=[ \t\n]|$)"
    )

    matches = []

    # Беремо послідовність § 1, § 2 ... § 168.
    expected = 1

    for match in pattern.finditer(full_text):
        number = int(match.group(1))

        if number == expected:
            matches.append(match)
            expected += 1

        if expected == 169:
            break

    if len(matches) != 168:
        raise ValueError(
            "Не вдалося надійно виділити всі "
            "168 параграфів Правопису. "
            f"Знайдено послідовно: {len(matches)}. "
            "Потрібно перевірити структуру PDF."
        )

    index = {}

    for i, match in enumerate(matches):
        number = int(match.group(1))

        start = match.start()

        if i + 1 < len(matches):
            end = matches[i + 1].start()
        else:
            # Для останнього параграфа не додаємо
            # весь залишок PDF без перевірки.
            end = min(
                len(full_text),
                start + 20000
            )

        text = full_text[start:end].strip()

        page_number = None

        for position, page in page_positions:
            if position <= start:
                page_number = page
            else:
                break

        index[number] = {
            "paragraph": number,
            "page": page_number,
            "text": text,
        }

    return index



def find_pravopys_rules(query, limit=5):
    """Пошук параграфів Правопису 2026
    з урахуванням категорії мовної помилки.

    Повертає кандидатів на релевантні правила,
    а не автоматично підтверджені порушення.
    """

    if not isinstance(query, str) or not query.strip():
        return []

    if limit <= 0:
        return []

    index = build_pravopys_index()

    def normalize(text):
        return (
            text.lower()
            .replace("’", "'")
            .replace("ʼ", "'")
            .replace("`", "'")
        )

    query_lower = normalize(query)

    # Категорії мають різні нормативні ознаки.
    categories = {
        "foreign_apostrophe": {
            "triggers": [
                "обєкт", "об'єкт",
                "іншомов", "запозичен",
                "ін'єкц", "інєкц",
            ],
            "expressions": [
                "апостроф",
                "іншомовного походження",
            ],
        },
        "apostrophe": {
            "triggers": ["апостроф"],
            "expressions": [
                "апостроф",
            ],
        },
        "geographical_names": {
            "triggers": [
                "географіч", "назва річки",
                "назви річок", "назва держав",
                "назви держав", "україни",
                "дніпро",
            ],
            "expressions": [
                "географічні назви",
                "географічні власні назви",
                "з великої букви",
                "з великої літери",
            ],
        },
        "capitalization": {
            "triggers": [
                "велика літера", "велика буква",
                "малої літери", "малої букви",
                "власні назви",
            ],
            "expressions": [
                "великої букви",
                "великої літери",
                "власні назви",
            ],
        },
        "subordinate_clause": {
            "triggers": [
                "складнопідряд", "підрядн",
                "поясніть чому",
                "безконтрольно це",
            ],
            "expressions": [
                "підрядн",
                "складнопідрядн",
                "кома",
            ],
        },
        "punctuation": {
            "triggers": [
                "пунктуац", "кома",
                "розділовий знак",
            ],
            "expressions": [
                "кома",
                "підрядн",
                "розділові знаки",
            ],
        },
        "separate_writing": {
            "triggers": [
                "будьласка", "будь ласка",
                "окремо", "разом",
            ],
            "expressions": [
                "окремо",
                "частки",
                "написання слів",
            ],
        },
        "hyphen": {
            "triggers": ["дефіс", "через дефіс"],
            "expressions": [
                "дефіс",
                "через дефіс",
            ],
        },
        "soft_sign": {
            "triggers": [
                "м'який знак",
                "знак м'якшення",
            ],
            "expressions": [
                "м'який знак",
                "знак м'якшення",
            ],
        },
        "declension": {
            "triggers": [
                "відмінюван", "відмінок",
                "закінчення",
            ],
            "expressions": [
                "відмінювання",
                "відмінок",
                "закінчення",
            ],
        },
    }

    active_categories = []

    for name, settings in categories.items():
        if any(
            trigger in query_lower
            for trigger in settings["triggers"]
        ):
            active_categories.append(name)

    # Підсилюємо пошукові терміни, але
    # не вважаємо їх нормативним доказом.
    search_terms = set(
        re.findall(
            r"[а-щьюяєіїґ]{4,}",
            query_lower
        )
    )

    expressions = []

    for name in active_categories:
        expressions.extend(
            categories[name]["expressions"]
        )

    results = []

    for number, rule in index.items():
        text = normalize(rule["text"])

        # Початок параграфа важливіший
        # для визначення його тематики.
        heading_area = text[:350]

        words = set(
            re.findall(
                r"[а-щьюяєіїґ]{4,}",
                text
            )
        )

        score = len(search_terms & words)

        for expression in expressions:
            if expression in heading_area:
                score += 12
            elif expression in text:
                score += 3

        # Для іншомовних слів з апострофом
        # пріоритетним кандидатом є § 138.
        if "foreign_apostrophe" in active_categories:
            if number == 138:
                score += 60

        # для всіх випадків з апострофом:
        # застосовність залежить від слова.

        # Для визначених випадків іншомовного
        # апострофа не пропонуємо загальний § 7.
        if (
            "foreign_apostrophe" in active_categories
            and number == 7
        ):
            continue
        
        if score <= 0:
            continue

        results.append({
            "paragraph": number,
            "page": rule["page"],
            "text": rule["text"],
            "score": score,
        })

    results.sort(
        key=lambda item: (
            -item["score"],
            item["paragraph"],
        )
    )

    return results[:limit]



    

def _split_large_block(label, text, max_chars):
    """Розбити блок на шматки без пропуску слів;
    повністю зберігає порядок.
    """

    # На стиках намагаємося не розривати речення.
    sentences = re.split(r"(?<=[.!?])\s+", text)

    result = []
    current = ""

    for sentence in sentences:

        # Довгі речення ділимо на безпечні фрагменти.
        while len(sentence) > max_chars:

            if current:
                result.append((label, current))
                current = ""

            cut = sentence.rfind(" ", 1, max_chars + 1)

            if cut < max_chars // 2:
                cut = max_chars

            result.append((label, sentence[:cut]))
            sentence = sentence[cut:].lstrip()

        if not sentence:
            continue

        proposed = (
            (current + " " + sentence).strip()
            if current
            else sentence
        )

        if len(proposed) <= max_chars:
            current = proposed

        else:
            if current:
                result.append((label, current))

            current = sentence

    if current:
        result.append((label, current))

    return result


def build_chunks(blocks, max_chars=MAX_CHARS_PER_CHUNK):
    """Створити чергу з усього витягнутого тексту PDF/DOCX.

    blocks: список пар (розташування, текст).
    Повертає список частин.

    max_chars — розмір одного запиту,
    а не обмеження всього документа.
    """

    if max_chars < 500:
        raise ValueError(
            "Розмір частини має бути щонайменше 500 символів"
        )

    chunks = []
    buffer = []
    locations = []
    used = 0

    def flush():
        nonlocal buffer, locations, used

        if buffer:
            chunks.append({
                "number": len(chunks) + 1,
                "location": ", ".join(
                    dict.fromkeys(locations)
                ),
                "text": "\n\n".join(buffer),
            })

            buffer = []
            locations = []
            used = 0

    for location, text in blocks:

        if not text or not text.strip():
            continue

        label = str(location)

        # Резервуємо символи під позначку місця.
        capacity = max_chars - len(label) - 4

        if capacity < 200:
            raise ValueError(
                "Надто довга назва текстового блоку"
            )

        for piece_label, piece in _split_large_block(
            label,
            text.strip(),
            capacity,
        ):

            decorated = f"[{piece_label}]\n{piece}"

            addition = len(decorated) + (
                2 if buffer else 0
            )

            if used + addition > max_chars:
                flush()
                addition = len(decorated)

            buffer.append(decorated)
            locations.append(piece_label)

            used += addition

    flush()

    return chunks




def review_chunk(
    chunk,
    subject,
    grade,
    api_key,
    *,
    model=MODEL,
):
    """Двоетапна попередня експертиза:
    1. Комплексний аналіз і пошук мовних помилок.
    2. Звіряння мовних зауважень із Правописом 2026.

    Інтерфейс функції для app.py не змінено.
    """

    if not api_key:
        raise ValueError(
            "Відсутній API-ключ Gemini (GEMINI_API_KEY)"
        )

    instructions = load_instructions()

    def ask_gemini(task):
        """Надіслати запит і отримати текст відповіді."""

        payload = {
            "systemInstruction": {
                "parts": [
                    {"text": instructions}
                ]
            },
            "contents": [
                {
                    "role": "user",
                    "parts": [
                        {"text": task}
                    ],
                }
            ],
            "generationConfig": {
                "temperature": 0.1,
                "maxOutputTokens": 4096,
            },
        }

        request = Request(
            f"{API_URL}/{model}:generateContent",
            data=json.dumps(
                payload,
                ensure_ascii=False,
            ).encode("utf-8"),
            headers={
                "x-goog-api-key": api_key,
                "Content-Type": "application/json",
            },
            method="POST",
        )

        wait_for_request_slot()

        try:
            with urlopen(
                request,
                timeout=120,
            ) as response:
                result = json.load(response)

        
        except HTTPError as exc:
            if exc.code == 429:
                retry_after = exc.headers.get("Retry-After")

                try:
                    error_data = json.loads(
                        exc.read().decode("utf-8")
                    )
                    google_error = error_data.get("error", {})
                    message = str(
                        google_error.get(
                            "message",
                            "Перевищено обмеження Gemini API."
                        )
                    )
                except (ValueError, UnicodeError):
                    message = "Перевищено обмеження Gemini API."

                details = message[:1200]

                if retry_after:
                    details += (
                        f" Рекомендована затримка: "
                        f"{retry_after}."
                    )

                raise RuntimeError(
                    f"Gemini API HTTP 429: {details}"
                ) from None

            if exc.code in (401, 403):
                raise RuntimeError(
                    "Немає доступу до Gemini API "
                    "(HTTP 401/403)."
                ) from None

            if exc.code == 404:
                raise RuntimeError(
                    f"Модель {model} недоступна "
                    "(HTTP 404)."
                ) from None

            raise RuntimeError(
                f"Gemini API повернув HTTP {exc.code}."
            ) from None

        except (URLError, TimeoutError):
            raise RuntimeError(
                "Не вдалося з'єднатися з Gemini API."
            ) from None

        candidates = result.get("candidates") or []

        if not candidates:
            reason = (
                result.get("promptFeedback") or {}
            ).get("blockReason", "невідомо")

            raise RuntimeError(
                "Gemini не повернув відповідь. "
                f"Причина: {reason}."
            )

        candidate = candidates[0]

        parts = (
            candidate.get("content") or {}
        ).get("parts") or []

        answer = "\n".join(
            part["text"]
            for part in parts
            if isinstance(part, dict)
            and isinstance(part.get("text"), str)
            and part["text"].strip()
        ).strip()

        if not answer:
            raise RuntimeError(
                "Gemini повернув порожню відповідь."
            )

        return answer

    # ==========================================
    # ЕТАП 1. КОМПЛЕКСНА ЕКСПЕРТИЗА
    # ==========================================

    first_task = (
        f"Предмет: {subject or 'не зазначено'}\n"
        f"Клас: {grade}\n"
        f"Місце в посібнику: {chunk['location']}\n"
        f"Частина № {chunk['number']}\n\n"

        "Виконай попередню комплексну експертизу "
        "навчального матеріалу відповідно до "
        "системної інструкції.\n"

        
        "Проведи комплексну експертизу за всіма "
        "напрямами системної інструкції.\n"

        "У полі other_review сформуй окремі "
        "підрозділи з такими назвами:\n"
        "1. Логіко-семантична експертиза\n"
        "2. Наукова та фактологічна експертиза\n"
        "3. Педагогічна та методична експертиза\n"
        "4. Нормативна експертиза\n"
        "5. Антидискримінаційна експертиза\n"
        "6. Психологічна та вікова експертиза\n"
        "7. Інклюзивність та доступність\n"
        "8. Візуальна та графічна експертиза\n"
        "9. Академічна доброчесність та джерела\n"
        "10. Безпечність навчальної діяльності\n"
        "11. Цифрові та інтерактивні ресурси\n"
        "12. Підсумкова комплексна оцінка\n\n"

        "Для кожного напряму зазначай "
        "фактично перевірені аспекти, "
        "виявлені недоліки та рекомендації.\n"

        "Для кожного зауваження вкажи "
        "точну цитату, місце в матеріалі, "
        "пояснення, рекомендацію та статус.\n"

        "Якщо перевірку певного напряму "
        "неможливо провести через відсутність "
        "даних або технічних можливостей, "
        "зазнач «Не перевірено».\n"

        "Не вигадуй нормативних посилань, "
        "результатів перевірки джерел "
        "або описів зображень.\n"

        "Мовні зауваження не включай "
        "до поля other_review.\n\n"


        "Окремо знайди можливі мовні недоліки: "
        "орфографічні, пунктуаційні, "
        "помилки у формах слів, "
        "стилістичні недоліки, русизми "
        "та недоречні англіцизми.\n"

        "На цьому етапі мовні висновки "
        "є лише кандидатами для подальшої "
        "нормативної перевірки.\n"

        "Не вигадуй помилок і цитат. "
        "Кожна цитата має дослівно "
        "міститися у фрагменті.\n\n"

        "Поверни лише коректний JSON-об'єкт "
        "без Markdown-огорож і пояснень. "
        "Структура:\n"

        "{\n"
        '  "other_review": "Текст комплексної '
        'експертизи без мовних зауважень",\n'
        '  "language_candidates": [\n'
        "    {\n"
        '      "quote": "Точна цитата",\n'
        '      "issue": "Опис можливого недоліку",\n'
        '      "suggested": "Рекомендоване виправлення",\n'
        '      "search_query": "Тип мовного правила"\n'
        "    }\n"
        "  ]\n"
        "}\n"

        "Якщо мовних недоліків не виявлено, "
        "language_candidates має бути []. "
        "Якщо інших недоліків не виявлено, "
        "зазнач це в other_review.\n"

        "Не дублюй мовні зауваження "
        "в other_review.\n"

        "Відповідай українською мовою.\n\n"

        "<fragment>\n"
        f"{chunk['text']}\n"
        "</fragment>"
    )

    first_answer = ask_gemini(first_task)

    # ==========================================
    # ОБРОБКА РЕЗУЛЬТАТУ ПЕРШОГО ЕТАПУ
    # ==========================================

    json_text = first_answer.strip()

    # Допускаємо JSON в Markdown-огорожі.
    if json_text.startswith("```"):
        json_text = re.sub(
            r"^```(?:json)?\s*",
            "",
            json_text,
            flags=re.IGNORECASE,
        )
        json_text = re.sub(
            r"\s*```$",
            "",
            json_text,
        )

    try:
        first_result = json.loads(json_text)
    except json.JSONDecodeError:
        raise RuntimeError(
            "Gemini повернув результат експертизи "
            "не у форматі JSON. "
            "Потрібне повторне виконання."
        ) from None

    if not isinstance(first_result, dict):
        raise RuntimeError(
            "Некоректна структура результату Gemini."
        )

    other_review = first_result.get("other_review")
    language_candidates = first_result.get(
        "language_candidates"
    )

    if (
        not isinstance(other_review, str)
        or not isinstance(language_candidates, list)
    ):
        raise RuntimeError(
            "Gemini повернув неповний "
            "результат експертизи."
        )

    # Перевіряємо, чи цитати справді
    # присутні у вихідному матеріалі.
    verified_candidates = []

    for item in language_candidates:
        if not isinstance(item, dict):
            continue

        quote = str(item.get("quote") or "").strip()
        issue = str(item.get("issue") or "").strip()
        suggested = str(
            item.get("suggested") or ""
        ).strip()
        search_query = str(
            item.get("search_query") or ""
        ).strip()

        if not quote or not issue:
            continue

        if quote not in chunk["text"]:
            continue

        verified_candidates.append({
            "quote": quote,
            "issue": issue,
            "suggested": suggested,
            "search_query": search_query or issue,
        })

    # Якщо мовних кандидатів немає,
    # другий запит до Gemini не потрібний.
    if not verified_candidates:
        return {
            "answer": (
                other_review.strip()
                + "\n\n## Мовна експертиза\n"
                "Мовних зауважень, які вдалося "
                "передати на нормативну перевірку, "
                "немає."
            ),
            "model": model,
        }

    # ==========================================
    # ПОШУК ПРАВИЛ ПРАВОПИСУ
    # ==========================================

    normative_sections = []

    for number, item in enumerate(
        verified_candidates,
        start=1,
    ):
        rules = find_pravopys_rules(
    " ".join([
        item["search_query"],
        item["issue"],
        item["quote"],
    ]),
    limit=3,
)

        rule_parts = []

        
        for rule in rules:
            rule_parts.append(
                f"Український правопис (2026)\n"
                f"Параграф: § {rule['paragraph']}\n"
                f"Сторінка PDF: {rule['page']}\n"
                f"Текст нормативного положення:\n"
                f"{rule['text'][:1800]}"
            )


        normative_text = "\n\n".join(rule_parts)

        if not normative_text:
            normative_text = (
                "Релевантних положень Правопису "
                "автоматично не знайдено."
            )

        normative_sections.append(
            f"Кандидат № {number}\n"
            f"Цитата: {item['quote']}\n"
            f"Можлива проблема: {item['issue']}\n"
            f"Пропонована заміна: "
            f"{item['suggested']}\n"
            f"Запит пошуку: "
            f"{item['search_query']}\n"
            f"Знайдені нормативні фрагменти:\n"
            f"{normative_text}"
        )

    pravopys_context = "\n\n---\n\n".join(
        normative_sections
    )

    # ==========================================
    # ЕТАП 2. ЗВІРЯННЯ МОВНИХ ЗАУВАЖЕНЬ
    # ==========================================

    second_task = (
        "Виконай другий етап попередньої "
        "мовної експертизи.\n"

        "На першому етапі знайдено можливі "
        "мовні недоліки навчального матеріалу.\n"

        "Для кожного кандидата надано "
        "фрагменти офіційного видання "
        "«Український правопис» (2026), "
        "знайдені автоматично.\n\n"

        "ТВОЄ ЗАВДАННЯ:\n"

        "1. Перевір, чи справді цитата "
        "містить мовний недолік.\n"

        "2. Для орфографії, форм слів "
        "і пунктуації визнач, чи підтверджує "
        "надане положення Правопису "
        "запропоноване виправлення.\n"

        "3. Не вважай автоматично знайдений "
        "фрагмент доказом порушення норми.\n"

        "4. Якщо надане правило не стосується "
        "помилки або є неповним, зазнач: "
        "«Потребує додаткової перевірки "
        "за Правописом».\n"

        "5. Якщо помилка підтверджується "
        "змістом правила, наведи точну "
        "цитату з навчального матеріалу, "
        "рекомендоване виправлення "
        "та обґрунтування.\n"

        "6. Посилайся лише на надані "
        "нормативні фрагменти. "
        "Номер параграфа зазначай лише тоді, "
        "коли він однозначно встановлений "
        "у самому фрагменті.\n"

        "7. Стилістичні недоліки, русизми "
        "та недоречні англіцизми аналізуй "
        "окремо. Не називай їх порушеннями "
        "Правопису без відповідної норми.\n"

        "8. Відкидай хибні зауваження. "
        "Не вигадуй помилок або нормативних "
        "посилань.\n"

        "9. Не стверджуй, що перевірено "
        "всі положення Правопису.\n\n"

        "Сформуй розділ звіту "
        "«Мовна експертиза» з підрозділами:\n"
        "- Зауваження, підтверджені "
        "наданими положеннями Правопису;\n"
        "- Стилістичні та лексичні рекомендації;\n"
        "- Питання, що потребують "
        "додаткової експертної перевірки.\n\n"

        "Не повторюй комплексну експертизу "
        "з інших напрямів.\n"

        "Відповідай українською мовою.\n\n"

        "<pravopys_reference>\n"
        f"{pravopys_context}\n"
        "</pravopys_reference>"
    )

    language_review = ask_gemini(second_task)

    # ==========================================
    # ЄДИНИЙ ЗВІТ ДЛЯ APP.PY
    # ==========================================

    final_answer = (
        "## Комплексна експертиза\n\n"
        + other_review.strip()
        + "\n\n## Мовна експертиза\n\n"
        + language_review.strip()
    )

    return {
        "answer": final_answer,
        "model": model,
    }


