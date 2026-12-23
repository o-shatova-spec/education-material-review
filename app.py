from google.oauth2.credentials import Credentials
from googleapiclient.discovery import build
from google_reports import create_lesson_folders, create_google_report
from review_checkpoint import save_checkpoint, load_checkpoint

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
from visual_review import collect_visual_items, review_visual_item, review_visual_batch, extract_pptx_content

import time
from zipfile import ZipFile, BadZipFile

from tz_checks import check_file_volume as _check_file_volume, check_presentation_pdf, count_extent as tz_count_extent
from docx_page_counter import count_document_extent
from google_sheet_volume_writer import preview as preview_sheet_volume, write as write_sheet_volume, SHEET_ID
from tot_tz_review import render_tot_tz_review
from material_uploads import (MAX_ARCHIVE_BYTES, MAX_DOCUMENT_BYTES,
                              scan_documents_cached, cached_archive_inventory, upload_fingerprint)
from technical_matrix import matrix_workbook, TABLE_HEADERS, TEACHER_CONTENT, WORKSHEET_CONTENT, PRESENTATION_CONTENT
from gemini_limits import GeminiQuotaPaused
from model_router import observe_routes, AIRouterError, AIRouterPaused


def _volume_cache(key, compute):
    """Кеш тільки невеликих результатів у сесії, не байтів матеріалів."""
    from copy import deepcopy
    cache = st.session_state.setdefault('_verified_volume_cache_v1', {})
    if key in cache:
        result = cache.pop(key)
        cache[key] = result
        return deepcopy(result)
    result = compute()
    extent = result.get('extent', result)
    # Збої рендерингу не кешуємо як успішний результат.
    if extent.get('count') is not None:
        cache[key] = deepcopy(result)
        if len(cache) > 1200:
            cache.pop(next(iter(cache)))
    return result


def count_extent(filename, content):
    """Єдиний підрахунок PDF, PPTX і DOCX без Gemini."""
    key = ('count', filename.rsplit('.', 1)[-1].lower(),
           hashlib.sha256(content).digest())
    return _volume_cache(key, lambda: count_document_extent(filename, content, tz_count_extent))


def check_file_volume(filename, content, component, **kwargs):
    """Повторно використовує повну формальну перевірку незмінного документа."""
    key = ('technical', filename.rsplit('.', 1)[-1].lower(), component,
           tuple(sorted(kwargs.items())), hashlib.sha256(content).digest())
    result = _volume_cache(key, lambda: _check_file_volume(filename, content, component=component, **kwargs))
    result['filename'] = filename
    return result


st.set_page_config(page_title='Перевірка навчальних матеріалів', page_icon='📚', layout='wide')
st.markdown("""<style>
.stApp{background:white;color:#0b1534;color-scheme:light}
[data-testid=stSidebar]{background:radial-gradient(ellipse 85% 11% at 99% 101%,#fff5d7 98%,transparent 100%),radial-gradient(ellipse 85% 10% at 32% 103%,#d6e5ff 98%,transparent 100%),#f5f8fe;border-right:1px solid #e3ebf7}
[data-testid=stSidebarUserContent]{padding:1rem}
.block-container{padding:3.6rem 2rem 2rem;max-width:1510px}
h1,h2,h3,h4{color:#071334;letter-spacing:-.025em}
h1{font-size:clamp(23px,2.3vw,38px)!important;padding:0!important}
h3{font-size:clamp(17px,1.4vw,22px)!important;padding:0!important}
.steps{display:flex;justify-content:space-between;align-items:center;margin:6px 0 10px;gap:8px;flex-wrap:wrap;font-weight:600}
.steps i{height:1px;background:#bfcbda;flex:1}
.steps b{display:inline-block;border:1px solid #c6cfdd;border-radius:50%;width:31px;line-height:29px;text-align:center;margin-right:7px}
.active{background:#e0f7e5;color:#105f33;padding-right:10px;border-radius:20px}
.active b,button[kind=primary]{background:#078638!important;color:white!important;border-color:#078638!important}
[data-baseweb=radio]:has(input:checked){background:#e5f9e8;color:#075327}
[data-baseweb=radio]{padding:6px 10px;border-radius:8px;margin:0!important}
.st-key-tz [role=radiogroup]{gap:2px}
.st-key-source [role=radiogroup]{display:flex;flex-direction:row;gap:8px}
.st-key-source label[data-baseweb=radio]{flex:1;justify-content:center;background:#f2f5f9}
.st-key-source label[data-baseweb=radio]:has(input:checked){background:#dcf8e3}
[data-testid=stFileUploaderDropzone]{border:1px dashed #26995d;background:#f5fcf8;padding:16px}
[data-testid=stSidebar] button,.st-key-listing button{justify-content:flex-start;text-align:left}
.st-key-new button{background:#dfedff;border:0;color:#113c77;font-weight:700}
.st-key-listing [data-testid=stVerticalBlock]{gap:1px}
.st-key-listing button{min-height:26px;padding:2px 7px}
.st-key-listing button p{font-size:14px}
.st-key-listing button[kind=primary]{background:#ddf7e4!important;color:#095a31!important;border:0}
.brand{display:flex;align-items:center;gap:14px;font-size:21px;font-weight:750;line-height:1.17;margin-bottom:15px}
@media(max-width:950px){.block-container{padding-inline:1rem}.steps i{display:none}.steps{font-size:12px}}
.st-key-listing{gap:1px!important;padding:6px!important}
.st-key-listing button,.st-key-listing button>div,.st-key-listing button>div>span,[data-testid=stSidebar] button>div{justify-content:flex-start!important;text-align:left!important;min-height:27px!important}
.st-key-listing button{height:30px!important}
[data-testid=stRadioOption]{padding:6px 10px;border-radius:8px;margin:0!important;width:100%}
[data-testid=stRadioOption][data-selected=true]{background:#e1f8e6;color:#075327}
[data-testid=stRadioOption][data-selected=true]>div>div:first-child{background:#078638!important;border-color:#078638!important}
.st-key-source [data-testid=stRadioOption]{flex:1;display:flex;justify-content:center;background:#f2f5f9}
.st-key-source [data-testid=stRadioOption]>div{justify-content:center}
.st-key-source [data-testid=stRadioOption][data-selected=true]{background:#ddf7e4}
[data-testid=stFileUploaderDropzoneInstructions]{display:none}
[data-testid=stFileUploaderDropzone] button p{font-size:0}
[data-testid=stFileUploaderDropzone] button p:after{content:"Обрати";font-size:15px}
[data-testid=stFileUploaderDropzone]{justify-content:center;min-height:96px}
[data-testid=stFileUploaderDropzone]:after{content:"PDF · DOCX · PPTX";font-size:13px;color:#38644d}
.st-key-zipzone [data-testid=stFileUploaderDropzone]:after{content:"ZIP · до 500 МБ"}
.st-key-listing [data-testid=stElementContainer]{min-height:0}
.st-key-listing [data-testid=stElementContainer]{min-height:32px!important;flex-shrink:0!important}
.st-key-source [role=radiogroup],.st-key-tz [role=radiogroup]{width:100%!important}
.st-key-source [data-testid=stRadio],.st-key-tz [data-testid=stRadio]{width:100%!important}
.st-key-source [data-testid=stRadioOption]{min-width:28%;padding:9px!important}
.st-key-tz [data-testid=stRadioOption]{min-width:100%}
.st-key-source [data-testid=stRadioOption]>div>div:first-child{display:none}
.st-key-source [data-testid=stRadioOption] p{font-weight:600}
.st-key-listing button p{line-height:1.1}
@media(max-width:1250px){.st-key-listing [data-testid=stElementContainer]{min-height:42px!important}}
</style>""",unsafe_allow_html=True)
# Авторизація користувача через Google
if not st.user.is_logged_in:
    st.title("Перевірка навчальних матеріалів")
    st.info(
        "Для роботи із застосунком та збереження "
        "результатів перевірки увійдіть через Google."
    )

    if st.button(
        "Увійти через Google",
        type="primary",
        use_container_width=True
    ):
        st.login()

    st.stop()

# Інформація про авторизованого користувача
ss = st.session_state
def reset_inputs():
    for k in list(ss):
        if k.startswith("subject_") or k in {"lesson_title","selected_review_tool","selected_mode","general_choice","tot_choice","ui_grade","ui_kind","ui_mode","drive_item","review_ui"}:
            del ss[k]
    ss.pop("_material_upload_index_v2",None)
    ss.ui_epoch=ss.get("ui_epoch",0)+1

epoch=str(ss.get("ui_epoch",0))
with st.sidebar:
    st.markdown("""<div class="brand"><svg width="55" height="50" viewBox="0 0 60 48"><path d="M30 44Q20 36 3 40V5Q20 1 30 10V44M30 10Q40 1 57 5V40" fill="none" stroke="#1374de" stroke-width="3"/><path d="M30 44Q42 36 57 40" stroke="#ffca05" stroke-width="4" fill="none"/></svg>Перевірка<br>навчальних<br>матеріалів</div>""",unsafe_allow_html=True)
    st.divider()
    st.write(":blue[:material/account_circle:]",st.user.get("name") or st.user.get("email") or "Профіль")
    st.caption(":green[:material/check_circle:] Google підключено")
    st.divider()
    st.button("Нова перевірка",key="new",icon=":material/home:",on_click=reset_inputs,use_container_width=True)
    with st.popover("Мої перевірки",icon=":material/layers:",use_container_width=True):
        st.caption("Запуски в цьому сеансі")
        history=st.empty()
    reports_panel = st.popover("Звіти",icon=":material/bar_chart:",use_container_width=True)
    with reports_panel:
        folder_id=st.secrets.get("google_drive",{}).get("root_folder_id")
        if folder_id:
            st.link_button("Відкрити папку звітів",f"https://drive.google.com/drive/folders/{folder_id}")
        else:
            st.info("Папку звітів ще не налаштовано.")
    catalog=st.popover("Довідник предметів",icon=":material/menu_book:",use_container_width=True)
    settings=st.popover("Налаштування",icon=":material/settings:",use_container_width=True)
with settings:
    st.caption("Діагностика системи")
    diagnostic_slot = st.empty()
    diagnostic_slot.text("\n".join(ss.get("diagnostic_events", [])[-100:]) or "Подій ще немає.")
    tools_visible=st.toggle("Додаткові інструменти обліку та базової перевірки")
    if st.button("Створити папку для звітів"):
        try:
            access_token = st.user.tokens.get("access")

            if not access_token:
                st.error("Google access token недоступний.")
            else:
                credentials = Credentials(token=access_token)

                drive = build(
                    "drive",
                    "v3",
                    credentials=credentials,
                    cache_discovery=False
                )

                folder_metadata = {
                    "name": "Перевірка навчальних матеріалів",
                    "mimeType": "application/vnd.google-apps.folder",
                }

                folder = drive.files().create(
                    body=folder_metadata,
                    fields="id,name,webViewLink"
                ).execute()

                st.success("Папку Google Drive створено!")
                st.write("Назва:", folder["name"])
                st.write("ID:", folder["id"])
                st.link_button(
                    "Відкрити папку",
                    folder.get("webViewLink")
                    or f"https://drive.google.com/drive/folders/{folder['id']}"
                )

        except Exception as exc:
            st.error(
                f"Не вдалося створити папку: "
                f"{type(exc).__name__}: {exc}"
            )
    if st.button("Перевірити доступ до Google Drive"):
        try:
            access_token = st.user.tokens.get("access")

            if not access_token:
                st.error(
                    "Google access token недоступний. "
                    "Перевірте налаштування OAuth."
                )
            else:
                credentials = Credentials(token=access_token)

                drive = build(
                    "drive",
                    "v3",
                    credentials=credentials,
                    cache_discovery=False
                )

                root_folder_id = st.secrets["google_drive"]["root_folder_id"]

                folder = drive.files().get(
                    fileId=root_folder_id,
                    fields="id,name,mimeType",
                    supportsAllDrives=True
                ).execute()

                if folder.get("mimeType") == "application/vnd.google-apps.folder":
                    st.success(
                        "Google Drive підключено. "
                        f"Папка: {folder['name']}"
                    )
                else:
                    st.warning("Вказаний ID не належить папці.")

        
        except Exception as exc:
            from googleapiclient.errors import HttpError

            if isinstance(exc, HttpError):
                st.error(
                    f"Помилка Google Drive API: HTTP {exc.resp.status}"
                )
                st.write(
                    "Деталі:",
                    str(exc.error_details)
                )
            else:
                st.error(
                    f"Помилка: {type(exc).__name__}: {exc}"
                )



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

    elif file.name.lower().endswith(".pptx"):
        blocks, links = extract_pptx_content(data)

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

       
        # У PDF пробіли можуть виникати під час вилучення тексту.
        # Тому не вважаємо їх самостійним доказом помилки.
        if not location.startswith("Сторінка PDF"):
            for m in re.finditer(r'[ \t]{2,}', text):
                fragment = text[
                    max(0, m.start() - 25):m.end() + 25
                ].replace('\n', ' ')

                add_finding(
                    findings,
                    location,
                    'Оформлення: перевірити пробіли',
                    fragment,
                    'Перевірити пробіли в оригінальному документі.',
                    'Евристика форматування'
                )

        # Попередня оцінка складності тексту.
        # Лінії для відповідей пропускаємо.
        for line in text.splitlines():
            line = line.strip()

            if not line:
                continue

            if re.search(r'_{5,}', line):
                continue

            for sentence in re.split(r'(?<=[.!?])\s+', line):
                word_count = len(WORD_RE.findall(sentence))

                if word_count > 35:
                    add_finding(
                        findings,
                        location,
                        'Вікова доступність: складне речення',
                        sentence[:280],
                        'Перевірити зрозумілість тексту '
                        'для відповідного класу.',
                        'Евристика: понад 35 слів; '
                        'не нормативний поріг'
                    )


    for location, url in links:
        analyze_source(url, location, findings, seen_urls)
    return findings, total_chars


def csv_bytes(findings):
    out = StringIO()
    writer = csv.DictWriter(out, fieldnames=list(findings[0]), delimiter=';')
    writer.writeheader()
    writer.writerows(findings)
    return out.getvalue().encode('utf-8-sig')



# ---------------- ПАКЕТНА КОМПЛЕКСНА ЕКСПЕРТИЗА ----------------
# Мовна перевірка, передбачена agent.py, залишається без змін.
def selected_documents(mode, source_files, fingerprint=None):
    # Індекс архіву містить тільки метадані та посилання на джерело.
    # Байти документа завантажуються в пам'ять лише під час його перевірки.
    indexed, warnings = scan_documents_cached(mode, source_files, st.session_state, fingerprint=fingerprint)
    documents = [
        {'key': item.sha256 + ':' + item.name, 'name': item.name,
         'file': item, 'size': item.size}
        for item in indexed
    ]
    unique = {item['key']: item for item in documents}
    return list(unique.values()), warnings


CORE_COMPONENTS = ('teacher_guide', 'worksheet', 'presentation')
COMPONENT_TITLES = {
    'teacher_guide':'Посібник / матеріали для вчительства',
    'worksheet':'Робочий аркуш учнівства',
    'presentation':'Презентація',
    'auxiliary':'Допоміжний матеріал',
    None:'Тип не визначено',
}

def _normalized_material_name(value):
    return ' '.join(re.sub(r'[_\-–—]+', ' ', str(value).casefold()).split())

def detect_component(filename):
    parts = str(filename).replace(chr(92), '/').split('/')
    folders = [_normalized_material_name(p) for p in parts[:-1]]
    if any(p.startswith(('допоміжні файли', 'додаткові матеріали', 'допоміжні матеріали', 'additional files', 'auxiliary')) for p in folders):
        return 'auxiliary'
    name = _normalized_material_name(parts[-1])
    if any(word in name for word in ('робочий аркуш','робочого аркуша','робочий зошит','worksheet')):
        return 'worksheet'
    if any(word in name for word in (
        'посібник вчителя','учительський посібник','посібник учителя',
        'вчительський посібник','посібник для вчительства','методичний посібник',
        'навчально методичні матеріали для вчительства',
        'навчально методичні матеріали для вчителя',
        'навчально методичні матеріали для учителя',
        'методичні матеріали для вчительства','teacher guide','конспект',
    )):
        return 'teacher_guide'
    if name.endswith('.pptx') or any(word in name for word in ('презентац','presentation','слайди')):
        return 'presentation'
    return None

def lesson_info(filename):
    parts = str(filename).replace(chr(92), '/').split('/')
    # Explicit lesson folders take precedence over arbitrary numbers in filenames.
    for part in list(reversed(parts[:-1])) + [parts[-1]]:
        m = re.match(r'(?i)^\s*урок\s*[_ .-]*(\d{1,3})(?=[ _.:–—-]|$)\s*[ _.:–—-]*\s*(.*)$', part)
        if m and int(m.group(1)) > 0:
            tail = m.group(2).strip()
            if part == parts[-1]:
                tail = re.sub(r'\.(?:docx|pptx|pdf|xlsx|csv|ipynb|py)$', '', tail, flags=re.I)
            return int(m.group(1)), tail
    for part in list(reversed(parts[:-1])) + [parts[-1]]:
        m = re.match(r'^\s*(\d{1,3})(?=[ _.:–—-]|$)\s*[ _.:–—-]*\s*(.*)$', part)
        if m and int(m.group(1)) > 0:
            return int(m.group(1)), m.group(2).strip() if part != parts[-1] else ''
    return None, ''

def archive_extra_inventory(mode, uploads, fingerprint=None):
    """Метадані інших файлів на всіх рівнях; ZIP-контейнери не є матеріалами."""
    output = []
    try:
        for entry in cached_archive_inventory(mode, uploads, st.session_state, fingerprint=fingerprint):
            name = entry['name']
            number, title = lesson_info(name)
            output.append({'name':name, 'lesson_number':number, 'lesson_title':title,
                           'component':detect_component(name),
                           'format':name.rsplit('.',1)[-1].upper() if '.' in name.rsplit('/',1)[-1] else 'Без розширення',
                           'size':entry['size']})
        return output, []
    except Exception as exc:
        return output, [f'Не вдалося сформувати інвентар інших файлів ZIP: {exc}']


def _technical_status(status):
    status = str(status or '').strip().casefold()
    if status in ('відповідає', 'відповідає вимозі щодо обсягу'):
        return 'Відповідає'
    if status in ('не відповідає', 'грубе порушення'):
        return 'Не відповідає'
    if 'не перевірено' in status or 'не оцінено' in status:
        return 'Не перевірено повністю' if 'повністю' in status else 'Не перевірено'
    return 'Потребує уточнення'

def _aggregate_status(statuses):
    statuses = list(statuses)
    if not statuses:
        return 'Не перевірено'
    if 'Не відповідає' in statuses:
        return 'Не відповідає'
    if 'Не перевірено' in statuses:
        return 'Не перевірено'
    if 'Не перевірено повністю' in statuses:
        return 'Не перевірено повністю'
    if 'Потребує уточнення' in statuses:
        return 'Потребує уточнення'
    return 'Відповідає'

def _criterion_for(documents, prefix):
    values = []
    for row in documents:
        checks = [c for c in (row.get('volume') or {}).get('checks', [])
                  if str(c.get('requirement','')).casefold().startswith(prefix.casefold())]
        values.extend(_technical_status(c.get('status')) for c in checks)
        if not checks:
            values.append('Не перевірено')
    return _aggregate_status(values)

def structured_report(rows, notes=(), *, subject='', grade=None, extra_files=(), lesson_title='', ai_mode=False):
    """Звіт у попередньому затвердженому форматі; оцінки беруться лише з перевірок."""
    tables = {k:[] for k in TABLE_HEADERS}
    groups = {}
    details = []
    inventory = []
    unknown = []
    labels = {'teacher_guide':'Конспект','worksheet':'Робочий аркуш','presentation':'Презентація'}
    rows = list(rows)
    extra_files = list(extra_files)
    def location(row):
        number, title = lesson_info(row['name'])
        if row.get('lesson_number') is not None:
            number = row['lesson_number']
        return number, title or row.get('lesson_title') or lesson_title or ''
    def kind_of(r):
        return r.get('component') or (r.get('volume') or {}).get('component')
    def note(n,k,name,criterion,status,explanation):
        details.append({'lesson':n,'component':k,'file':name,'criterion':criterion,'status':status,'explanation':explanation})
    def indicator(docs,prefix):
        status=_criterion_for(docs,prefix)
        return {'Відповідає':'Так','Не відповідає':'Ні','Не перевірено повністю':'Частково (не всі елементи перевірено)',
                'Потребує уточнення':'Потребує уточнення','Не перевірено':'Не перевірено'}.get(status,'Не перевірено')
    def counts(docs,kind):
        parts=[]
        for r in docs:
            v=r.get('volume') or {}
            extent=v.get('extent') or {}
            number=extent.get('count')
            if number is None:
                parts.append('Не встановлено')
                continue
            unit=extent.get('unit')
            quantity=f'{number} ' + ('слайдів' if unit=='слайди' else 'стор.')
            if kind=='teacher_guide':
                parts.append(quantity)  # Не застосовуємо чвертну норму до уроку.
                continue
            if kind=='presentation' and unit!='слайди':
                parts.append(quantity+' (PDF; слайди не підтверджено)')
                continue
            volume_checks=[c for c in v.get('checks',[]) if str(c.get('requirement','')).startswith('мінімально')]
            status=_aggregate_status(_technical_status(c.get('status')) for c in volume_checks)
            suffix={'Відповідає':' ✓','Не відповідає':' — Ні','Потребує уточнення':' — Частково',
                    'Не перевірено':' — Не перевірено','Не перевірено повністю':' — Не перевірено повністю'}.get(status,' — Не перевірено')
            parts.append(quantity+suffix)
        return ' / '.join(parts) if parts else 'Не знайдено'
    for r in rows:
        n,title=location(r)
        kind=kind_of(r)
        if n is not None:
            g=groups.setdefault(n,{'title':'','rows':[]})
            if title and not g['title']:g['title']=title
            g['rows'].append(r)
        else:
            unknown.append(r)
        v=r.get('volume') or {}
        extent=v.get('extent') or {}
        filename=r['name'].rsplit('/',1)[-1]
        comp=COMPONENT_TITLES.get(kind,'Тип не визначено')
        inventory.append({'lesson':n,'component':comp,'file':filename,'format':extent.get('format') or r['name'].rsplit('.',1)[-1].upper(),
                          'volume':extent.get('count'),'unit':extent.get('unit'),'path':r['name'],
                          'note':r.get('error') or v.get('note')})
        if kind=='auxiliary':
            if r.get('error'):
                note(n,comp,filename,'Облік допоміжного матеріалу','Не перевірено',str(r['error']))
            continue
        checks=v.get('checks',[])
        if not checks:
            note(n,comp,filename,'Автоматична перевірка','Не перевірено',r.get('error') or v.get('note') or 'Тип не визначено.')
        for check in checks:
            note(n,comp,filename,check.get('requirement','Вимога'),_technical_status(check.get('status')),
                 (str(check.get('clause') or '')+' · '+str(check.get('explanation') or '')).strip(' ·'))
    for r in extra_files:
        n,title=location(r)
        if n is not None:
            g=groups.setdefault(n,{'title':'','rows':[]})
            if title and not g['title']:g['title']=title
        inventory.append({'lesson':n,'component':COMPONENT_TITLES.get(kind_of(r),'Інший файл'),'file':r['name'].rsplit('/',1)[-1],
                          'format':r.get('format'),'path':r['name'],'note':'Лише облік; код, дані та інші допоміжні файли не перевірялися.'})
    # Preserve rows without a lesson number, but do not invent a lesson or merge
    # unrelated unnumbered files as if they were one complete lesson.
    numbered = [(n,g) for n,g in sorted(groups.items())]
    unnumbered = [(None,{'title':location(r)[1],'rows':[r]}) for r in unknown if kind_of(r) in CORE_COMPONENTS]
    complete_count=0
    for n,g in numbered+unnumbered:
        present={kind:[r for r in g['rows'] if kind_of(r)==kind] for kind in CORE_COMPONENTS}
        missing=[COMPONENT_TITLES[k] for k,docs in present.items() if not docs]
        if n is not None:
            complete_count+=not missing
            note(n,'Комплектність',None,'Наявність основних компонентів','Повний' if not missing else 'Неповний',
                 'Усі три компоненти наявні.' if not missing else 'Не знайдено: '+', '.join(missing))
        elif g['rows']:
            note(None,'Комплектність',g['rows'][0]['name'],'Ідентифікація уроку','Не перевірено','Номер уроку не встановлено; файл показано окремим рядком.')
        for k,docs in present.items():
            if n is None and not docs:
                continue
            row={'Предмет':subject,'Клас':grade,'Урок':n if n is not None else 'Не встановлено',
                 'Файл':' / '.join(r['name'].rsplit('/',1)[-1] for r in docs) if docs else 'Не знайдено',
                 'Тема уроку':g['title'] or 'Не встановлено'}
            row['Формат']=indicator(docs,'Формат файлу') if docs else 'Не знайдено'
            if len(docs)>1:
                note(n,COMPONENT_TITLES[k],row['Файл'],'Кілька файлів компонента','Потребує уточнення','Значення обсягу наведено окремо, не підсумовано; перевірки агреговано за всіма версіями.')
            if k in ('teacher_guide','worksheet'):
                row['Обсяг']=counts(docs,k)
                row['Шрифт 14 пт']=indicator(docs,'Розмір шрифту') if docs else 'Не перевірено'
            else:
                row['Слайди (мін. 10)']=counts(docs,k)
                row['16:9']=indicator(docs,'Пропорції 16:9') if docs else 'Не перевірено'
            # A free-form expert narrative is not a validated result for these
            # discrete criteria. Do not spend more tokens or guess statuses.
            semantic=TEACHER_CONTENT if k=='teacher_guide' else WORKSHEET_CONTENT if k=='worksheet' else PRESENTATION_CONTENT
            for criterion in semantic:
                row[criterion]='Див. експертний звіт' if ai_mode and docs and all(r.get('expert_complete') for r in docs) else 'Не оцінювалося (без ШІ)' if not ai_mode else 'Не перевірено'
            tables[labels[k]].append(row)
    detail_summary=[
        f'Предмет: {subject or "Не встановлено"}; клас: {grade if grade is not None else "Не встановлено"}.',
        f'Уроків із встановленим номером: {len(numbered)}; повних комплектів: {complete_count}; основних документів: {sum(kind_of(r) in CORE_COMPONENTS for r in rows)}; інших файлів: {len(inventory)-sum(kind_of(r) in CORE_COMPONENTS for r in rows)}.',
        'Обсяг аркуша: окремо «мінімально 1–2» (п. 3.2) і «мінімально 3–4» (п. 9.2). Слайди: «мінімально 10–15» (пп. 3.2, 4.3, 9.2). Верхнє значення інтервалу не є максимумом. За 10–14 слайдів обсяг потребує уточнення формулювання.',
        'Обсяг посібника наведено фактично по файлах; чвертну норму не застосовано без підтвердження періоду.',
        'Показники форматування оцінюються за фактично охопленими елементами документа. Деталі та межі перевірки наведено нижче.'
    ]
    return matrix_workbook(tables,detail_summary+list(notes)+details,inventory,
                           subject=subject,grade=grade,
                           mode_note='Формальні перевірки + наявний експертний звіт. Змістові клітинки без структурованого висновку не позначаються як «Так».' if ai_mode else 'Перевірка ТЗ без ШІ. Змістові критерії не оцінювалися; формальні критерії наведено за фактичними результатами локальних перевірок.')


CRITERIA = [
    'Логіко-семантична експертиза',
    'Наукова та фактологічна експертиза',
    'Педагогічна та методична експертиза',
    'Нормативна експертиза',
    'Антидискримінаційна експертиза',
    'Психологічна та вікова експертиза',
    'Інклюзивність та доступність',
    'Візуальна та графічна експертиза',
    'Академічна доброчесність та джерела',
    'Безпечність навчальної діяльності',
    'Цифрові та інтерактивні ресурси',
    'Підсумкова комплексна оцінка',
]


def normalize_heading(value):
    value = re.sub(r'[*_`#]', '', str(value))
    return re.sub(r'\s+', ' ', value).strip().lower().rstrip(' :.')


HEADING_MAP = {normalize_heading(s): i for i, s in enumerate(CRITERIA)}
HEADING_MAP.update({
    'академічна доброчесність та використання джерел': 8,
    'цифрові та інтерактивні навчальні ресурси': 10,
})
HEADING_RE = re.compile(
    r'^\s*(?:#{1,6}\s*)?(?:\*\*)?(?:\d{1,2}\.\s*)?'
    r'(?P<title>[^\n:]{4,130}?)(?:\*\*)?\s*(?::\s*(?P<inline>.*))?$'
)


def group_ai_sections(results):
    grouped = {i: [] for i in range(len(CRITERIA))}
    language, unrecognized = [], []
    for key in sorted(results, key=int):
        item = results[key]
        current, lines, recognized = None, [], False
        location = item['location']

        def save():
            if current is None:
                return
            data = '\n'.join(lines).strip()
            if current == 'language':
                language.append((location, data))
            else:
                grouped[current].append((location, data))

        for line in item.get('answer', '').splitlines():
            match = HEADING_RE.match(line)
            next_section = None
            inline = ''
            if match:
                title = normalize_heading(match.group('title'))
                if title == 'мовна експертиза':
                    next_section = 'language'
                elif title in HEADING_MAP:
                    next_section = HEADING_MAP[title]
                inline = (match.group('inline') or '').strip()
            if next_section is not None:
                save()
                current = next_section
                lines = [inline] if inline else []
                recognized = True
            elif current is not None:
                lines.append(line)
        save()
        if not recognized:
            unrecognized.append((location, item.get('answer', '')))
    return grouped, language, unrecognized


def text_status(entries):
    if not entries:
        return 'Не перевірено'
    texts = [s.lower() for _, s in entries]
    explicit = re.compile(
        r'(?<!не )виявлено (?:суттєв\w* |фактичн\w* |груб\w* )?'
        r'(?:помилк\w*|недолік|порушенн\w*|невідповідн\w*)|'
        r'(?:містить|наявна|наявні) (?:помилк\w*|порушенн\w*|невідповідн\w*)'
    )
    if any(explicit.search(x) for x in texts):
        return 'Виявлено'
    if all('не перевірено' in x or 'не проведено' in x for x in texts):
        return 'Не перевірено'
    if any('потребує' in x or 'рекомендац' in x or 'зауваження:' in x or
           'не перевірено' in x or 'не проведено' in x for x in texts):
        return 'Потребує перевірки'
    if all('не виявлено' in x or 'зауважень немає' in x for x in texts):
        return 'Не виявлено'
    return 'Потребує перевірки'


def visual_status(review):
    values = list(review.get('visual_results', {}).values())
    if not values:
        return 'Не перевірено'
    if any(v.get('status') == 'Виявлено' for v in values):
        return 'Виявлено'
    if any(v.get('status') == 'Потребує перевірки' for v in values):
        return 'Потребує перевірки'
    if not review.get('visual_complete'):
        return 'Потребує перевірки'
    if all(v.get('status') == 'Немає візуальних об’єктів' for v in values):
        return 'Не перевірено'
    return 'Не виявлено'


STATUS_MARKER = {
    'Виявлено': '🔴',
    'Не виявлено': '🟢',
    'Потребує перевірки': '🟠',
    'Не перевірено': '⚪',
}


def review_text_with_retry(chunk, subject, grade, api_key, notify=None, *, stage_cache=None, stage_checkpoint=None):
    """Збережена назва; резервні маршрути працюють всередині кожного API-запиту."""
    if notify:
        notify('request', 1, 1, None)
    with observe_routes(lambda message: notify('route', 1, 1, message) if notify else None):
        try:
            answer = review_chunk(chunk, subject, grade, api_key,
                                  stage_cache=stage_cache, stage_checkpoint=stage_checkpoint)
        except RuntimeError as exc:
            if notify:
                notify('failed', 1, 1, str(exc))
            raise
    if notify:
        notify('success', 1, 1, None)
    return answer


def review_visual_with_retry(items, subject, grade, api_key, notify=None, *, visual_cache=None, partial_checkpoint=None):
    with observe_routes(lambda message: notify('route', 1, 1, message) if notify else None):
        return review_visual_batch(items, subject, grade, api_key, notify=notify,
                                   visual_cache=visual_cache, partial_checkpoint=partial_checkpoint)


def build_tz_report(review):
    """Підготувати звіт за фактично перевіреними вимогами ТЗ."""
    volume = review.get('tz_volume') or {}
    extent = volume.get('extent') or {}
    checks = volume.get('checks') or []

    
    sections = [{
        'heading': 'Перевірка фактичного обсягу матеріалу',
        'paragraphs': [
            f"Формат: {extent.get('format', 'Не встановлено')}",
            (
                f"Фактичний обсяг: {extent.get('count')} "
                f"{'сторінок' if extent.get('format') == 'PDF' else 'слайдів'}"
                if extent.get('count') is not None
                else "Фактичний обсяг: не встановлено"
            ),
            f"Метод визначення: {extent.get('method', 'Не встановлено')}",
        ],
    }]


    if checks:
        sections.append({
            'heading': 'Відповідність окремим положенням ТЗ',
            'paragraphs': [
                {
                    'Пункт ТЗ': check.get('clause', ''),
                    'Вимога': check.get('requirement', ''),
                    'Фактичний обсяг': check.get('count', ''),
                    'Результат': check.get('status', ''),
                    'Обґрунтування': check.get('explanation', ''),
                }
                for check in checks
            ],
        })

    if volume.get('note'):
        sections.append({
            'heading': 'Примітки та обмеження перевірки',
            'paragraphs': [volume['note']],
        })

    sections.append({
        'heading': 'Статус перевірки',
        'paragraphs': [
            'Це частковий звіт: перевірено лише обсяг документа. '
            'Інші вимоги технічного завдання ще не оцінено.'
        ],
    })

    return {
        'title': 'Звіт про перевірку відповідності технічному завданню',
        'metadata': {
            'Файл': review.get('name', ''),
            'Предмет': review.get('subject', ''),
            'Клас': review.get('grade', ''),
        },
        'sections': sections,
    }


def render_report(review):
    grouped, language, unrecognized = group_ai_sections(review['results'])
    report = [
        '# Результати попередньої перевірки',
        f"**Файл:** {review['name']}",
        f"**Предмет:** {review['subject']}",
        f"**Клас:** {review['grade']}",
        '**Обмеження:** Статуси текстової перевірки визначено за відповідями ШІ; '
        'вони потребують перевірки фахівцем.',
    ]
    st.caption(f"Текстових частин: {len(review['results'])}/{len(review['chunks'])} · "
               f"Візуальних елементів: {len(review.get('visual_results', {}))}/"
               f"{review.get('visual_total', '—')}")
    # Не маскуємо збій Gemini під 12 експертних статусів «Не перевірено».
    if not review['results'] and not review.get('visual_results'):
        message = ('Перевірку цього документа НЕ проведено. '
                   'Немає жодної успішної відповіді Gemini. '
                   'Причина зазначена вище; після усунення помилки натисніть загальну кнопку повторно.')
        st.error(message)
        report.append('**Статус документа:** Помилка аналізу — перевірку не проведено.')
        for error in dict.fromkeys(review.get('errors', [])):
            report.append(f'- Технічна помилка: {error}')
        return '\n\n'.join(report)
    if not review.get('text_complete') or not review.get('visual_complete'):
        st.warning('Перевірка не повністю завершена. Показано наявні результати; '
                   'для продовження можна повторно натиснути загальну кнопку.')

    
    criterion_statuses = []

    for idx, title in enumerate(CRITERIA):
        entries = grouped[idx]

        if idx == 7:
            status = visual_status(review)

        elif idx == 11:
            # Підсумкова оцінка враховує попередні 11 критеріїв.
            if not review.get('text_complete') or not review.get('visual_complete'):
                status = 'Потребує перевірки'
            elif 'Виявлено' in criterion_statuses:
                status = 'Виявлено'
            elif any(
                s in ('Не перевірено', 'Потребує перевірки')
                for s in criterion_statuses
            ):
                status = 'Потребує перевірки'
            else:
                # Навіть за відсутності виявлених проблем
                # потрібне підтвердження експерта.
                status = 'Потребує перевірки'

        else:
            status = text_status(entries)

        if idx != 11:
            criterion_statuses.append(status)

        marker = STATUS_MARKER[status]

        title = title.replace('експертиза', 'перевірка')
        report.append(f'## {title} — {status}')
        with st.expander(f'{marker} {title} — {status}'):
            if idx == 7:
                visual_results = review.get('visual_results', {})
                if not visual_results:
                    st.info('Візуальних результатів ще немає.')
                    report.append('Візуальну перевірку не завершено.')
                for visual in visual_results.values():
                    location = visual.get('location', '')
                    summary = visual.get('summary', '')
                    st.markdown(f'**{location} — {visual.get("status", "Не перевірено")}**')
                    st.write(summary)
                    report.append(f'**{location}:** {summary}')
                    for finding in visual.get('findings', []):
                        issue = finding.get('issue', '')
                        advice = finding.get('recommendation', '')
                        obj = finding.get('object', 'Об’єкт')
                        st.markdown(f'- **{obj}:** {issue}  **Рекомендація:** {advice}')
                        report.append(f'- **{obj}:** {issue}. **Рекомендація:** {advice}')
                
                for note in review.get('visual_notes', []):
                    st.warning(note)
                    report.append(f'**Обмеження:** {note}')

            elif idx == 11:
                # Підсумок формується за статусами 11 критеріїв.
                # Оригінальний текст Gemini зберігаємо окремо.

                status_counts = {
                    name: criterion_statuses.count(name)
                    for name in STATUS_MARKER
                }

                summary = [
                    f"**Загальний статус:** {status}",
                    "",
                    "**Результати за 11 критеріями:**",
                    f"- Виявлено проблем: {status_counts['Виявлено']}",
                    f"- Потребують перевірки: "
                    f"{status_counts['Потребує перевірки']}",
                    f"- Не перевірено: "
                    f"{status_counts['Не перевірено']}",
                    f"- Зауважень не виявлено: "
                    f"{status_counts['Не виявлено']}",
                    "",
                    "**Висновок:** Автоматизована перевірка "
                    "не є остаточним експертним рішенням. "
                    "Результати потребують перевірки фахівцем."
                ]

                summary_text = "\n".join(summary)

                st.markdown(summary_text)
                report.append(summary_text)

                if entries:
                    st.markdown(
                        "**Первинний висновок Gemini "
                        "(непідтверджений):**"
                    )

                    report.append(
                        "**Первинний висновок Gemini "
                        "(непідтверджений):**"
                    )

                    for location, content in entries:
                        st.caption(location)
                        st.markdown(content)
                        report.append(
                            f"**{location}**\n\n{content}"
                        )

            elif not entries:
                st.caption(
                    'У відповіді ШІ немає висновку '
                    'за цим критерієм.'
                )
                report.append('Результат не сформовано.')

            else:
                for location, content in entries:
                    st.caption(location)
                    st.markdown(content)
                    report.append(f'**{location}**\n\n{content}')

    report.append('## Мовна перевірка')
    with st.expander('📝 Мовна перевірка — усі сторінки'):
        if not language:
            st.info('Результатів мовної перевірки немає.')
        for location, content in language:
            st.caption(location)
            st.markdown(content)
            report.append(f'**{location}**\n\n{content}')

    if unrecognized:
        st.warning('Частина відповіді ШІ не розподілилася за категоріями.')
        report.append('## Нерозпізнані частини відповіді')
        with st.expander('Нерозпізнані відповіді'):
            for location, content in unrecognized:
                st.caption(location)
                st.markdown(content)
                report.append(f'**{location}**\n\n{content}')

    for error in dict.fromkeys(review.get('errors', [])):
        report.append(f'**Обмеження перевірки:** {error}')
    report.append('*Результат є попереднім ШІ-аналізом, а не офіційним експертним висновком.*')
    return '\n\n'.join(report)


# Окрема навігація; попередній функціонал основного аналізатора не змінено.
def course_list(n):
    common=["Українська мова","Українська література","Зарубіжна література","Іноземна мова","Англійська мова"]
    if n<=4:
        return ["Українська мова","Літературне читання","Математика","Я досліджую світ","Англійська мова","Інформатика","Мистецтво","Фізична культура","Дизайн і технології"]
    if n<7:
        common+=["Математика","Пізнаємо природу","Здоров’я, безпека та добробут"]
    elif n<10:
        common+=["Алгебра","Геометрія","Біологія","Фізика","Хімія"]
    else:
        common+=["Алгебра і початки аналізу","Геометрія","Біологія і екологія","Фізика і астрономія","Хімія","Громадянська освіта","Біохімія"]
    return common+["Географія","Історія України","Інформатика","Технології","Мистецтво","Фізична культура"]

def get_drive_item(link):
    match=re.search(r"(?:/d/|[?&]id=)([\w-]+)",link)
    if urlsplit(link).hostname!="drive.google.com" or not match:
        raise ValueError("Вставте посилання на окремий файл Google Drive.")
    token=st.user.tokens.get("access")
    if not token:
        raise ValueError("Увійдіть повторно та надайте доступ до Google Drive.")
    api=build("drive","v3",credentials=Credentials(token=token),cache_discovery=False).files()
    params=dict(fileId=match[1],supportsAllDrives=True)
    meta=api.get(**params,fields="name,size").execute()
    name=meta["name"]
    if not name.lower().endswith((".pdf",".pptx",".docx",".zip")):
        raise ValueError("Підтримуються PDF, DOCX, PPTX або ZIP.")
    limit=MAX_ARCHIVE_BYTES if name.lower().endswith(".zip") else MAX_DOCUMENT_BYTES
    if not 0<int(meta.get("size",0))<=limit:
        raise ValueError("Перевірте розмір файлу.")
    data=api.get_media(**params).execute()
    if len(data)>limit:
        raise ValueError("Файл перевищує ліміт.")
    return name,data

with catalog:
    st.caption("Приклади курсів за класами. Можна ввести власний курс.")
    for n in [1,5,7,10]:
        st.markdown(f"**{n}–{ {1:4,5:6,7:9,10:12}[n]} класи**")
        st.write(", ".join(course_list(n)))

title,helpbox,logout=st.columns([6,1.15,1.05])
title.title("Перевірка навчальних матеріалів")
title.caption("Аналіз змісту, мови, методики, візуального оформлення та відповідності ТЗ")
with helpbox.popover("Довідка",icon=":material/help_outline:"):
    st.write("Оберіть клас, предмет і ТЗ. Завантажте документи з комп’ютера або за посиланням на файл Google Drive.")
    st.write("Для ТОТ називайте файли «Урок 1 Конспект.docx» або групуйте їх у папки «Урок 1». За один запуск перевіряються до двох уроків. Для продовження виберіть той самий пакет і предмет.")
    st.write("Перевірка ТОТ охоплює до 120 документів. Висновки ШІ потребують перевірки фахівцем.")
    st.markdown(f"[Український правопис]({PRAVOPYS_URL})")
if logout.button("Вийти",icon=":material/logout:"):
    st.logout()
progress_slot=st.empty()
def show_step(step):
    parts=[f'<span class="{"active" if i==step else ""}"><b>{i}</b>{s}</span>' for i,s in enumerate(["Налаштування","Завантаження","Перевірка","Результати"],1)]
    progress_slot.markdown('<div class="steps">'+'<i></i>'.join(parts)+'</div>',unsafe_allow_html=True)

def pick(key,item):
    ss[key]=item
main,guide=st.columns([2.25,1])
with main:
    with st.container(border=True):
        st.subheader(":green[:material/tune:] 1. Відомості про матеріали")
        a,b,c=st.columns([1,1.7,1.35])
        grade=a.selectbox("Клас",range(1,13),index=9,format_func=lambda n:f"{n} клас",key="ui_grade")
        field=f"subject_{grade}"
        subjects=course_list(grade)
        subject=b.selectbox("Навчальний предмет / курс",subjects,index=None,accept_new_options=True,placeholder="Оберіть або введіть",key=field) or ""
        kind=c.selectbox("Тип матеріалу",["Комплект матеріалів","Окремий урок","Навчальний посібник","Навчально-методичний посібник"],format_func=lambda v:"Комплект уроків" if v=="Комплект матеріалів" else v,key="ui_kind")
    with st.container(border=True,key="tz"):
        st.subheader(":green[:material/description:] 2. Вид перевірки")
        labels = {"general_tz":"Перевірка ТЗ (без ШІ)", "general_full":"Комплексна перевірка ТЗ та змісту з ШІ", "content":"Перевірка змісту з ШІ", "tot_tz":"Перевірка ТЗ (без ШІ)", "tot_full":"Комплексна перевірка ТЗ та змісту з ШІ"}
        def select_mode(key):
            if ss.get(key):
                ss.selected_mode = ss[key]
                ss["tot_choice" if key == "general_choice" else "general_choice"] = None
        if "selected_mode" not in ss:
            ss.selected_mode = "general_tz"
        st.markdown("**Загальна перевірка навчальних матеріалів**")
        st.radio("Загальна перевірка", ["general_tz","general_full","content"], index=["general_tz","general_full","content"].index(ss.selected_mode) if ss.selected_mode in ("general_tz","general_full","content") else None, format_func=labels.get, key="general_choice", on_change=select_mode, args=("general_choice",), label_visibility="collapsed")
        st.divider()
        st.markdown("**Перевірка навчальних матеріалів для ТОТ**")
        st.radio("Перевірка ТОТ", ["tot_tz","tot_full"], index=["tot_tz","tot_full"].index(ss.selected_mode) if ss.selected_mode in ("tot_tz","tot_full") else None, format_func=labels.get, key="tot_choice", on_change=select_mode, args=("tot_choice",), label_visibility="collapsed")
        review_mode = ss.selected_mode
        is_tot = review_mode.startswith("tot_")
    upload=st.container(border=True)
with guide:
    with st.container(border=True):
        st.subheader(":green[:material/menu_book:] Предмети за класами")
        for lo,hi in [(1,4),(5,9),(10,12)]:
            if lo<=grade<=hi:
                st.markdown(f":green-background[**⌄　{lo}–{hi} класи**]")
                with st.container(height=390,key="listing"):
                    for item in subjects:
                        chosen=item==subject
                        st.button(item,key=f"item{grade}_{item}",icon=":material/check_circle:" if chosen else ":material/radio_button_unchecked:",type="primary" if chosen else "tertiary",use_container_width=True,on_click=pick,args=(field,item))
            else:
                st.button(f"{lo}–{hi} класи",icon=":material/chevron_right:",use_container_width=True,on_click=pick,args=("ui_grade",lo))
    st.info("Оберіть предмет зі списку або введіть назву курсу.",icon=":material/info:")
with upload:
    st.subheader(":green[:material/upload:] 3. Завантаження матеріалів")
    with st.container(key="source"):
        mode=st.radio("Спосіб завантаження",["Файли","Папка","ZIP-архів"],horizontal=True,label_visibility="collapsed",key="ui_mode")
    zipped=mode=="ZIP-архів"
    with st.container(key="zipzone" if zipped else "docszone"):
        uploads=st.file_uploader("Перетягніть файли сюди або оберіть на комп’ютері",type=["zip"] if zipped else ["pdf","docx","pptx"],accept_multiple_files="directory" if mode=="Папка" else not zipped,key="local_"+mode+epoch)
    if uploads:
        ss.pop("drive_item",None)
    st.caption(("ZIP до 500 МБ · " if zipped else "")+"До 100 МБ на документ. Для перевірки ШІ фрагменти матеріалів передаються налаштованим провайдерам ШІ. Завантажуйте лише дозволені матеріали без персональних даних.")
    drive,action=st.columns(2)
    with drive.popover("Додати з Google Drive",icon=":material/add_to_drive:"):
        if uploads:
            st.info("Спочатку приберіть локальні файли.")
        else:
            link=st.text_input("Посилання на файл або ZIP",key="link"+epoch)
            if st.button("Додати файл"):
                try:
                    ss.drive_item=get_drive_item(link.strip())
                except ValueError as err:
                    st.error(str(err))
                except Exception:
                    st.error("Не вдалося завантажити файл. Перевірте доступ до нього в Google Drive.")
    if "drive_item" in ss:
        name,data=ss.drive_item
        obj=BytesIO(data)
        obj.name,obj.size=name,len(data)
        mode="ZIP-архів" if name.lower().endswith(".zip") else "Файли"
        uploads=obj if mode=="ZIP-архів" else [obj]
        st.write(name)
        st.button("Прибрати файл",on_click=ss.pop,args=("drive_item",None))
    lesson_title=""
    if uploads and not is_tot:
        lesson_title=st.text_input("Назва або номер уроку для звіту",key="lesson_title")
    if uploads and is_tot:
        st.caption("ТОТ · номер уроку має бути в назві файлу або папки. ")
    items=([uploads] if mode=="ZIP-архів" else uploads) if uploads else []
    file_fingerprint=upload_fingerprint(mode, uploads)
    signature=(grade,subject,kind,review_mode,lesson_title,mode,file_fingerprint)
    if not items:
        ss.get("_material_upload_index_v2",{}).pop("main",None)
    if ss.get("review_ui")!=signature:
        ss.pop("review_ui",None)
    progress_box=action.empty()
    resume_box=action.empty()
    resume_rendered = False
    requested_resume = ss.pop("_review_resume_signature", None) == signature
    clicked_start = progress_box.button("Продовжити перевірку" if "review_ui" in ss else "Розпочати перевірку",type="primary",disabled=not(subject.strip() and uploads),use_container_width=True)
    start = bool((clicked_start or requested_resume) and subject.strip() and uploads)

def _resume_current_review():
    ss["_review_resume_signature"] = signature

def show_resume_button():
    """Індикатор не затуляє кнопку після паузи; клік явно запускає відновлення."""
    global resume_rendered
    if resume_rendered:
        return
    resume_rendered = True
    resume_box.button("Продовжити перевірку", key="resume_paused_review",
                      type="primary", use_container_width=True,
                      on_click=_resume_current_review)

def show_review_progress(value, text="Триває перевірка"):
    from html import escape
    text = escape(str(text))
    value = max(0, min(100, int(value * 100)))
    progress_box.markdown(f'<div role="progressbar" aria-valuenow="{value}" aria-valuemin="0" aria-valuemax="100" style="position:relative;background:#dcefe2;border-radius:8px;overflow:hidden;height:44px"><div style="position:absolute;inset:0 auto 0 0;width:{value}%;background:#078638"></div><div style="position:relative;text-align:center;line-height:44px;font-weight:700;color:#102d20;text-shadow:0 0 3px white">{text} · {value}%</div></div>', unsafe_allow_html=True)
# Не блокуємо весь ансамбль через квоту однієї моделі.
# model_router самостійно перевіряє доступність конкретного маршруту.
if start:
    show_review_progress(0, "Підготовка")
    ss.review_ui=signature
    ss.runs=([f"{grade} клас · {subject} · {'ТОТ' if is_tot else 'Загальне ТЗ'} · {len(items)} файл(ів)"]+ss.get("runs",[]))[:20]
history.write(ss.get("runs") and "\n\n".join(ss.runs) or "Запусків ще немає.")
show_step(2 if subject else 1)
if not subject.strip() or ("review_ui" not in ss and not tools_visible):
    st.stop()
if is_tot:
    if "review_ui" in ss:
        def tot_route_notice(message):
            events = ss.setdefault("diagnostic_events", [])
            events.append(message)
            ss.diagnostic_events = events[-100:]
            diagnostic_slot.text("\n".join(ss.diagnostic_events))
        with observe_routes(tot_route_notice):
            render_tot_tz_review(subject,grade,mode,uploads,show_step,start,use_ai=review_mode=="tot_full",progress_callback=show_review_progress,upload_identity=file_fingerprint,resume_callback=show_resume_button)
    st.stop()
try:
    documents, upload_notes = selected_documents(mode, uploads, file_fingerprint)
except Exception as exc:
    documents, upload_notes = [], [f'Помилка завантаження: {exc}']

with settings:
    for note in upload_notes:
        st.warning(note)
if upload_notes:
    st.warning("Не всі файли доступні для перевірки. Деталі — у налаштуваннях.")

if not documents and not tools_visible:
    st.warning("Не знайдено доступних документів. Перевірте формат і розмір файлів.")
    st.stop()
with settings:
    st.markdown("**Файли та параметри перевірки**")
    if documents:
        st.write(f'Обрано документів: **{len(documents)}**')
        st.caption(' · '.join(d['name'] for d in documents))

    
        st.markdown('**Автоматично визначені типи матеріалів**')

        component_options = {
            'Не визначено': None,
            'Допоміжний матеріал': 'auxiliary',
            'Робочий аркуш учнівства': 'worksheet',
            'Презентація': 'presentation',
            'Посібник учителя': 'teacher_guide',
        }

        component_labels = {
            value: label
            for label, value in component_options.items()
        }

        for document in documents:
            filename = document['name']
            detected_type = detect_component(filename)

            document['component'] = detected_type
            document['lesson_title'] = lesson_title.strip()

            label = component_labels.get(
                detected_type, 'Не визначено'
            )

            if detected_type is None:
                st.warning(
                    f'{filename} — тип не вдалося визначити автоматично.'
                )
            else:
                st.caption(f'{filename} — {label}')

        # Ручне виправлення потрібне лише у виняткових випадках.
        with st.expander('Виправити тип матеріалу, якщо визначено неправильно'):
            for document in documents:
                filename = document['name']
                current_type = document['component']
                current_label = component_labels.get(
                    current_type, 'Не визначено'
                )

                selected_type = st.selectbox(
                    f'Тип матеріалу: {filename}',
                    options=list(component_options.keys()),
                    index=list(component_options.keys()).index(current_label),
                    key='component_override_' + hashlib.md5(
                        document['key'].encode('utf-8')
                    ).hexdigest(),
                )

                document['component'] = component_options[selected_type]

    st.caption(
        'До 100 МБ на документ.'
    )


    # Окремий кількісний облік лише за ввімкнених додаткових інструментів.
    if tools_visible:
        st.header("3. Підрахунок сторінок і слайдів без ШІ")
        st.caption(
            "Результати можна переглянути та експортувати в CSV. "
            "DOCX рахуємо після локального перетворення в PDF через LibreOffice. "
            "Серверна верстка може відрізнятися від Microsoft Word."
        )

    COUNT_COLUMN_MAP = {
        ("teacher_guide", ".docx"): "C",
        ("teacher_guide", ".pdf"): "D",
        ("presentation", ".pdf"): "E",
        ("presentation", ".pptx"): "F",
        ("worksheet", ".docx"): "G",
        ("worksheet", ".pdf"): "H",
    }


    def lesson_number_from_filename(filename):
        return lesson_info(filename)[0]


    def preliminary_tz_status(component, count):
        """Індикатор за текстом Додатка 1; неоднозначні межі не приховуємо."""
        if count is None:
            return "Не встановлено", "Точний обсяг файлу не отримано"
        if component == "presentation":
            if count < 10:
                return "Нижче нижнього порога", "Додаток 1, пп. 4.3, 9.2: мінімально 10–15 слайдів"
            if count < 15:
                return "Потребує уточнення", "10–14 слайдів: формулювання 10–15 неоднозначне"
            return "Не нижче верхнього орієнтира", "15+ слайдів; верхню межу ТЗ не встановлює"
        if component == "worksheet":
            if count < 3:
                return "Потребує уточнення", "Пп. 4.2 і 9.2 суперечать один одному: 1–2 проти 3–4 сторінок"
            if count == 3:
                return "Потребує уточнення", "3 сторінки: у п. 9.2 мінімально 3–4"
            return "Не нижче верхнього орієнтира", "4+ сторінки за п. 9.2; верхню межу не встановлено"
        if component == "teacher_guide":
            return "Лише підрахунок", f"{count} сторінок"
        return "Тип не визначено", "Оберіть тип матеріалу вручну"


    volume_rows = []
    for doc in documents:
        filename = doc["name"]
        suffix = "." + filename.rsplit(".", 1)[-1].lower()
        component = doc.get("component")
        target_col = COUNT_COLUMN_MAP.get((component, suffix))

        # Для кожного файлу окремий редагований номер уроку.
        # Нуль означає, що номер ще не встановлено.
        detected_lesson = lesson_number_from_filename(filename)
        lesson_input_key = (
            "volume_lesson_" + hashlib.sha256(
                doc["key"].encode("utf-8")
            ).hexdigest()[:20]
        )
        selected_lesson = st.number_input(
            f"Номер уроку — {filename}",
            min_value=0,
            max_value=999,
            value=detected_lesson or 0,
            step=1,
            key=lesson_input_key,
            help="Якщо номер не розпізнано, введіть його вручну. "
                 "0 означає, що номер невідомий.",
        )
        lesson_no = int(selected_lesson) if selected_lesson else None
        doc["lesson_number"] = lesson_no

        if not tools_visible:
            continue
        try:
            extent = count_extent(filename, doc["file"].getvalue())
            count = extent.get("count")
            # Невідомі значення та DOCX без точного підрахунку не підмінюємо оцінкою.
            if count is not None:
                count = int(count)
            tz_status, tz_note = preliminary_tz_status(component, count)
            volume_rows.append({
                "Предмет": subject.strip(),
                "Клас": grade,
                "Урок": lesson_no,
                "Назва файлу": filename,
                "Тип матеріалу": component or "Не визначено",
                "Формат": suffix.lstrip(".").upper(),
                "Обсяг": count,
                "Одиниця": extent.get("unit", ""),
                "Метод": extent.get("method", ""),
                "Колонка Google Таблиці": target_col or "Потрібно визначити тип",
                "Контроль ТЗ": tz_status,
                "Пояснення до ТЗ": tz_note,
                "Примітка про підрахунок": extent.get("note", ""),
            })
        except Exception as exc:
            st.warning(f"{filename}: не вдалося визначити обсяг: {exc}")

    if volume_rows:
        st.dataframe(volume_rows, hide_index=True, use_container_width=True)
        for item in volume_rows:
            title = item["Назва файлу"].replace("\\", "/").rsplit("/", 1)[-1]
            message = f"{title}: {item['Контроль ТЗ']} — {item['Пояснення до ТЗ']}"
            if item["Контроль ТЗ"] == "Нижче нижнього порога":
                st.error(message)
            elif item["Контроль ТЗ"] in ("Потребує уточнення", "Не встановлено", "Тип не визначено"):
                st.warning(message)
            elif item["Контроль ТЗ"] == "Лише підрахунок":
                st.caption(message)
            else:
                st.success(message)
        output = StringIO()
        columns = list(volume_rows[0])
        writer = csv.DictWriter(output, fieldnames=columns, delimiter=";")
        writer.writeheader()
        writer.writerows(volume_rows)
        st.download_button(
            "Завантажити облік обсягів (CSV) — без Gemini",
            data=output.getvalue().encode("utf-8-sig"),
            file_name="oblik_obsyagiv_bez_gemini.csv",
            mime="text/csv",
            key="download_offline_volume_csv",
        )
        # Автоматично переносимо лише перевірені числові дані у структуру
        # наданого зразка: A галузь/назва блоку; B урок; C:H обсяг.
        st.subheader('Запис у Google Таблицю за зразком')
        st.caption(
            'Нові уроки додаються окремим блоком за предметом і класом. '
            'Наявні числа та формули не перезаписуються. '
            'Підсвічування ґрунтується тільки на аркуші «Норми ТЗ».'
        )
        st.link_button(
            'Відкрити таблицю обліку',
            f'https://docs.google.com/spreadsheets/d/{SHEET_ID}/edit'
        )

        current_signature = hashlib.sha256(json.dumps(
            {'subject': subject, 'grade': grade, 'items': volume_rows},
            ensure_ascii=False, sort_keys=True, default=str
        ).encode('utf-8')).hexdigest()

        if st.button('Перевірити, які клітинки заповняться', key='sheet_preview_counts'):
            try:
                token = st.user.tokens.get('access')
                proposal = preview_sheet_volume(token, volume_rows, subject, grade)
                st.session_state['volume_sheet_proposal'] = (
                    current_signature, proposal
                )
            except Exception as exc:
                st.session_state.pop('volume_sheet_proposal', None)
                st.error(f'Не вдалося перевірити Google Таблицю: {exc}')

        saved_proposal = st.session_state.get('volume_sheet_proposal')
        if saved_proposal and saved_proposal[0] == current_signature:
            proposal = saved_proposal[1]
            if proposal.get('conflicts'):
                st.error('Виявлено розбіжності між таблицею і новим підрахунком. '
                         'Запис заблоковано до перевірки.')
                st.dataframe(proposal['conflicts'], hide_index=True,
                             use_container_width=True)
            if proposal['issues']:
                for issue in proposal['issues']:
                    st.warning(issue)
            if proposal['proposed']:
                st.dataframe(proposal['proposed'], hide_index=True,
                             use_container_width=True)
            else:
                st.info('Немає нових значень для запису.')
            if proposal['ready'] and proposal['proposed']:
                if st.button('Підтвердити та записати ці значення',
                             type='primary', key='sheet_confirm_counts'):
                    try:
                        result = write_sheet_volume(
                            st.user.tokens.get('access'), volume_rows, subject, grade
                        )
                        st.success(result['message'])
                        st.session_state.pop('volume_sheet_proposal', None)
                    except Exception as exc:
                        st.error(
                            'Не вдалося записати дані. Можливо, для Google Sheets '
                            'потрібна додаткова OAuth-авторизація: '
                            f'{type(exc).__name__}: {exc}'
                        )

    # Окремий великий пакет: ніяких викликів ШІ, кожен файл підраховується.
    if tools_visible:
        st.subheader('Масовий облік: усі уроки з ZIP — без Gemini')
        st.caption(
            'Створи ZIP із папками «Урок 1», «Урок 2» тощо. '
            'ZIP до 500 МБ; PDF/DOCX/PPTX до 100 МБ на файл. '
            'Кожен урок займає один рядок тієї самої таблиці A:H.'
        )
        bulk_zip = st.file_uploader(
            'ZIP з усіма папками уроків', type=['zip'], key='volume_full_batch_zip'
        )


        def _bulk_type(path):
            return detect_component(path)


        @st.cache_data(show_spinner=False, max_entries=120)
        def _bulk_count_cached(file_name, raw):
            return count_extent(file_name, raw)


        def _bulk_archive(upload):
            rows = []
            selected, issues = scan_documents_cached('ZIP-архів', upload, st.session_state, slot='bulk')
            for entry in selected:
                name = entry.name
                lesson = lesson_number_from_filename(name)
                component = _bulk_type(name)
                if component == 'auxiliary':
                    continue
                ext = '.' + name.rsplit('.', 1)[-1].lower()
                column = COUNT_COLUMN_MAP.get((component, ext))
                if lesson is None:
                    issues.append(f'{name}: не знайдено номер уроку в папці чи назві')
                if column is None:
                    issues.append(f'{name}: неможливо встановити вид матеріалу')
                try:
                    extent = count_extent(name, entry.getvalue())
                    raw_count = extent.get('count')
                    count = int(raw_count) if raw_count is not None else None
                    if count is None:
                        issues.append(f'{name}: кількість сторінок/слайдів не встановлено — {extent.get("method", "")}')
                    rows.append({
                        'Предмет': subject.strip(), 'Клас': grade, 'Урок': lesson,
                        'Назва файлу': name,
                        'Тип матеріалу': component or 'Не визначено',
                        'Формат': ext[1:].upper(), 'Обсяг': count,
                        'Одиниця': extent.get('unit', ''),
                        'Метод': extent.get('method', ''),
                        'Колонка Google Таблиці': column or 'Потрібно визначити тип',
                    })
                except Exception as exc:
                    issues.append(f'{name}: не вдалося підрахувати: {exc}')
            return rows, issues

        if bulk_zip is not None:
            try:
                with st.spinner('Підраховую всі навчальні файли без ШІ…'):
                    bulk_rows, bulk_issues = _bulk_archive(bulk_zip)
                known = sum(x['Обсяг'] is not None for x in bulk_rows)
                st.write(f'Опрацьовано файлів: **{len(bulk_rows)}**, підраховано: **{known}**')
                st.dataframe(bulk_rows, hide_index=True, use_container_width=True)
                for issue in bulk_issues:
                    st.warning(issue)
                if bulk_rows:
                    # Групуємо відповідно до 6 колонок оригінального зразка.
                    from google_sheet_volume_writer import prepare_rows as _prepare_bulk_rows
                    grouped, group_issues = _prepare_bulk_rows(bulk_rows, subject, grade)
                    for issue in group_issues:
                        st.warning(issue)
                    matrix = []
                    found_lessons = {int(x['Урок']) for x in bulk_rows if isinstance(x.get('Урок'), int) and x['Урок'] > 0}
                    missing_lessons = [lesson for lesson in grouped if lesson not in found_lessons]
                    if missing_lessons:
                        st.warning('Відсутні папки уроків у межах наданого пакета: ' + ', '.join(map(str, missing_lessons)) + '. Для них запишемо тільки номер уроку, без вигаданих обсягів.')
                    for lesson, counts in grouped.items():
                        matrix.append({'Номер уроку': lesson, **{col: counts.get(col) for col in 'CDEFGH'}})
                    st.write('**Підсумок для таблиці за зразком — уроки, C:H**')
                    st.dataframe(matrix, hide_index=True, use_container_width=True)
                    output = StringIO()
                    csv_writer = csv.DictWriter(output, fieldnames=list(bulk_rows[0]), delimiter=';')
                    csv_writer.writeheader()
                    csv_writer.writerows(bulk_rows)
                    st.download_button('Завантажити повний облік CSV',
                                       output.getvalue().encode('utf-8-sig'),
                                       file_name='oblik_usih_urokiv.csv', mime='text/csv',
                                       key='download_full_volume_csv')
                    bulk_digest = hashlib.sha256(bulk_zip.getbuffer())
                    bulk_digest.update(subject.encode('utf-8'))
                    bulk_digest.update(str(grade).encode('utf-8'))
                    bulk_signature = bulk_digest.hexdigest()
                    if st.button('Перевірити запис у таблицю для всіх уроків',
                                 key='preview_bulk_sheet'):
                        try:
                            result = preview_sheet_volume(
                                st.user.tokens.get('access'), bulk_rows, subject, grade
                            )
                            st.session_state['bulk_sheet_proposal'] = (bulk_signature, result)
                        except Exception as exc:
                            st.error(f'Не вдалося відкрити таблицю: {exc}')
                    proposal_entry = st.session_state.get('bulk_sheet_proposal')
                    if proposal_entry and proposal_entry[0] == bulk_signature:
                        plan = proposal_entry[1]
                        if plan.get('proposed'):
                            st.dataframe(plan['proposed'], hide_index=True,
                                         use_container_width=True)
                        if plan.get('conflicts'):
                            st.error('Є розбіжності в уже записаних уроках. '
                                     'Порівняй старе та нове значення. '
                                     'Інші предмети не змінюються, а запис наразі заблоковано.')
                            st.dataframe(plan['conflicts'], hide_index=True,
                                         use_container_width=True)
                        for issue in plan.get('issues', []):
                            st.warning(issue)
                        if plan.get('ready') and plan.get('proposed'):
                            if st.button('Підтвердити запис усіх уроків',
                                         type='primary', key='write_bulk_sheet'):
                                try:
                                    result = write_sheet_volume(
                                        st.user.tokens.get('access'), bulk_rows, subject, grade
                                    )
                                    st.success(result['message'])
                                    st.session_state.pop('bulk_sheet_proposal', None)
                                except Exception as exc:
                                    st.error(f'Запис у Google Таблицю не виконано: {exc}')
            except (BadZipFile, RuntimeError, ValueError) as exc:
                st.error(f'Не вдалося прочитати ZIP: {exc}')


# Групування версій навчальних матеріалів.
# Підтримується будь-яка кількість файлів, включно з одним.

material_groups = {}

for document in documents:
    filename = document['name'].replace('\\', '/')
    parts = filename.rsplit('/', 1)

    folder = parts[0].lower() if len(parts) > 1 else ''
    basename = parts[-1]

    stem = basename.rsplit('.', 1)[0]
    stem = ' '.join(
        stem.lower().replace('_', ' ').replace('-', ' ').split()
    )

    component = document.get('component')
    group_key = (folder, stem, component)

    material_groups.setdefault(group_key, []).append(document)

if 'batch_reviews' not in st.session_state:
    st.session_state.batch_reviews = {}

# Стан кожного документа не змішується з іншими; перезапуск відбувається лише за зміни файлу / параметрів.
active_keys = [d['key'] + ':' + str(grade) + ':' + subject + ':' + review_mode for d in documents]

# Постійне збереження проміжних результатів перевірки.

def checkpoint_credentials():
    access_token = st.user.tokens.get("access")

    if not access_token:
        raise RuntimeError(
            "Немає Google access token для збереження перевірки."
        )

    return Credentials(token=access_token)


def checkpoint_key(document_key):
    """Окрема контрольна точка для користувача та параметрів."""
    user_email = str(st.user.get("email") or "").strip().lower()

    if not user_email:
        raise RuntimeError(
            "Не встановлено email авторизованого користувача."
        )

    return json.dumps(
        {
            "version": 1,
            "user": user_email,
            "document": document_key,
            "grade": grade,
            "subject": subject,
        },
        ensure_ascii=False,
        sort_keys=True,
    )


def save_review_progress(document_key, review):
    """Зберегти поточний стан документа в Google Drive."""
    root_id = st.secrets["google_drive"]["root_folder_id"]

    return save_checkpoint(
        checkpoint_credentials(),
        root_id,
        checkpoint_key(document_key),
        review,
    )


def load_review_progress(document_key):
    """Знайти збережену контрольну точку документа."""
    root_id = st.secrets["google_drive"]["root_folder_id"]

    return load_checkpoint(
        checkpoint_credentials(),
        root_id,
        checkpoint_key(document_key),
    )
  

# Базова автоматизована перевірка без Gemini API

if tools_visible:
    st.header("4. Базова перевірка без ШІ")
    st.caption(
        "Перевірка обсягу, окремих мовних, логічних "
        "та редакторських ознак. "
        "Висновки є попередніми й потребують оцінки фахівця."
    )

    if "offline_review_reports" not in st.session_state:
        st.session_state.offline_review_reports = {}

    if st.button(
        "Провести базову перевірку без Gemini",
        disabled=not documents,
        key="offline_review_start"
    ):
        offline_reports = {}

        for doc in documents:
            try:
                blocks, links = extract_document(doc["file"])
                findings, total_chars = analyze(blocks, links)

                component = doc.get("component")
                volume_checks = []
                document_bytes = doc["file"].getvalue()
                if component in CORE_COMPONENTS:
                    volume_result = check_file_volume(doc["name"], document_bytes, component=component)
                    volume = volume_result["extent"]
                    volume_checks = volume_result.get("checks", [])
                else:
                    volume = count_extent(doc["name"], document_bytes)
                document_bytes = None

            
                extent_count = volume.get("count")
                extent_format = volume.get("format")

                if extent_count is None:
                    extent_text = "Не встановлено"
                else:
                    number = int(extent_count)
                    last_two = number % 100
                    last_one = number % 10

                    if extent_format == "PDF":
                        forms = ("сторінка", "сторінки", "сторінок")
                    elif extent_format == "PPTX":
                        forms = ("слайд", "слайди", "слайдів")
                    else:
                        forms = None

                    if forms:
                        if 11 <= last_two <= 14:
                            unit = forms[2]
                        elif last_one == 1:
                            unit = forms[0]
                        elif 2 <= last_one <= 4:
                            unit = forms[1]
                        else:
                            unit = forms[2]

                        extent_text = f"{extent_count} {unit}"
                    else:
                        extent_text = (
                            f"{extent_count} "
                            f"{volume.get('unit', '')}"
                        ).strip()

                lines = [
                    "# Базова автоматизована перевірка",
                    f"**Документ:** {doc['name']}",
                    f"**Предмет:** {subject}",
                    f"**Клас:** {grade}",
                    f"**Обсяг тексту:** {total_chars} символів",
                    f"**Фактичний обсяг:** {extent_text}",
                    "",
                    "## Результати перевірки",
                    f"Кількість попередніх зауважень: {len(findings)}",
                    "",
                ]

                for number, finding in enumerate(findings, 1):
                    lines.extend([
                        f"### Зауваження {number}",
                        f"**Місце:** {finding.get('Місце', '')}",
                        f"**Категорія:** {finding.get('Категорія', '')}",
                        f"**Фрагмент:** {finding.get('Фрагмент', '')}",
                        f"**Рекомендація:** "
                        f"{finding.get('Рекомендація', '')}",
                        f"**Підстава:** "
                        f"{finding.get('Підстава / метод', '')}",
                        "",
                    ])

                if not findings:
                    lines.append(
                        "За реалізованими евристичними правилами "
                        "зауважень не виявлено."
                    )

                if volume_checks:
                    lines.append("## Перевірка обсягу за ТЗ")

                    for check in volume_checks:
                        lines.extend([
                            f"**Пункт:** {check.get('clause', '')}",
                            f"**Вимога:** {check.get('requirement', '')}",
                            f"**Результат:** {check.get('status', '')}",
                            f"**Пояснення:** "
                            f"{check.get('explanation', '')}",
                            "",
                        ])

                lines.extend([
                    "",
                    "## Обмеження",
                    "Перевірка виконана локальними правилами "
                    "без звернення до Gemini API.",
                    "Не проведено повної наукової, педагогічної, "
                    "нормативної або візуальної ШІ-перевірки.",
                    "Відсутність зауважень не підтверджує "
                    "відповідність усім вимогам.",
                ])

                offline_reports[doc["key"]] = {
                    "name": doc["name"],
                    "report": "\n".join(
                        str(line) for line in lines
                    ),
                    "count": len(findings),
                }

            except Exception as exc:
                st.error(
                    f"{doc['name']}: базову перевірку "
                    f"не завершено: {type(exc).__name__}: {exc}"
                )

        st.session_state.offline_review_reports = offline_reports

    for doc in documents:
        result = st.session_state.offline_review_reports.get(doc["key"])

        if not result:
            continue

        with st.expander(
            f"{result['name']} — "
            f"{result['count']} попередніх зауважень",
            expanded=True
        ):
            st.markdown(result["report"])

            st.download_button(
                "Завантажити результат базової перевірки",
                data=result["report"].encode("utf-8"),
                file_name=(
                    hashlib.sha256(
                        doc["key"].encode("utf-8")
                    ).hexdigest()[:12]
                    + "_basic_review.md"
                ),
                mime="text/markdown",
                key="offline_download_" + hashlib.sha256(
                    doc["key"].encode("utf-8")
                ).hexdigest()
            )


if review_mode == "general_tz":
    # The v2 key prevents old misclassified cached report rows being reused.
    local_key = "local_tz_matrix_" + hashlib.sha256(repr((signature,[(d['key'],d.get('component'),d.get('lesson_number')) for d in documents])).encode()).hexdigest()
    if start:
        show_step(3)
        previous_rows = {r['source_key']:r for r in ss.get(local_key, [])
                         if 'source_key' in r and 'error' not in r and (r.get('volume') or {}).get('extent', {}).get('count') is not None}
        rows = []
        for i, doc in enumerate(documents, 1):
            show_review_progress((i-1) / max(1,len(documents)), f'Документ {i}/{len(documents)}')
            component = doc.get('component')
            number, title = lesson_info(doc['name'])
            if doc.get('lesson_number') is not None:
                number = doc['lesson_number']
            base = {'name':doc['name'],'source_key':doc['key'],'component':component,'lesson_number':number,
                    'lesson_title':title or (lesson_title.strip() if lesson_title else '')}
            previous = previous_rows.get(doc['key'])
            if previous is not None:
                rows.append(previous)
                ss[local_key] = rows
                show_review_progress(min(.99,i / max(1,len(documents))), f'Опрацьовано {i}/{len(documents)}')
                continue
            try:
                raw = doc['file'].getvalue()
                if component in CORE_COMPONENTS:
                    volume = check_file_volume(doc['name'], raw, component=component)
                else:
                    volume = {'extent':count_extent(doc['name'],raw),'checks':[],
                              'note':'Допоміжний матеріал (лише облік)' if component=='auxiliary' else 'Тип не визначено'}
                rows.append({**base,'volume':volume})
            except Exception as exc:
                rows.append({**base,'error':str(exc)})
            finally:
                raw = None
            ss[local_key] = rows
            show_review_progress(min(.99,i / max(1,len(documents))), f'Опрацьовано {i}/{len(documents)}')
    rows = ss.get(local_key, [])
    if rows:
        extra_files, inventory_notes = archive_extra_inventory(mode,uploads,file_fingerprint)
        complete = len(rows)==len(documents) and not upload_notes and not inventory_notes and not any('error' in r for r in rows)
        show_step(4 if complete else 3)
        show_review_progress(1.0 if complete else min(.99,len(rows)/max(1,len(documents))), "Опрацювання завершено" if complete else "Частковий результат")
        st.download_button("Завантажити звіт", structured_report(rows, list(upload_notes)+inventory_notes, subject=subject.strip(), grade=grade, extra_files=extra_files, lesson_title=lesson_title), file_name="technical_review.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.stop()

if start:
    api_key = st.secrets.get('GEMINI_API_KEY')
    if not api_key:
        st.error('У Streamlit Secrets не налаштовано GEMINI_API_KEY. Запити не виконувалися.')
    else:
        visual_calls = 0
        run_had_errors = False
        router_paused = False
        run_started = time.monotonic()
        total_documents = len(documents)
        overall = None
        last_progress = [0.0]
        show_review_progress(0)

        ss.diagnostic_events = []
        # Технічний журнал у налаштуваннях.
        show_step(3)
        with settings, st.status('Перевірка запущена — підготовка документів', expanded=False) as run_status:
            def log_event(label, level='info'):
                elapsed = int(time.monotonic() - run_started)
                timestamp = f'{elapsed // 60:02d}:{elapsed % 60:02d}'
                ss.diagnostic_events.append(f'[{timestamp}] {level}: {label}')
                ss.diagnostic_events = ss.diagnostic_events[-100:]
                diagnostic_slot.text("\n".join(ss.diagnostic_events))

            # Повторно використовуємо результати для точно
            # однакових текстових частин без нового запиту до Gemini.
            def text_fingerprint(chunk):
                content = (
                    str(grade) + '\0'
                    + str(subject) + '\0'
                    + chunk['text']
                )
                return hashlib.sha256(
                    content.encode('utf-8')
                ).hexdigest()

            text_result_cache = {}

            for saved_review in st.session_state.batch_reviews.values():
                if (
                    saved_review.get('subject') != subject
                    or saved_review.get('grade') != grade
                ):
                    continue

                saved_results = saved_review.get('results', {})

                for saved_chunk in saved_review.get('chunks', []):
                    saved_result = saved_results.get(
                        str(saved_chunk['number'])
                    )

                    if saved_result and saved_result.get('answer'):
                        fingerprint = text_fingerprint(saved_chunk)
                        text_result_cache[fingerprint] = saved_result


            for index, doc in enumerate(documents):
                key = active_keys[index]
                document_started = time.monotonic()
                doc_no = index + 1
                filename = doc['name']
                run_status.update(label=f'Перевірка документа {doc_no}/{total_documents}', state='running')
                log_event(f'Розпочато документ {doc_no}/{total_documents}: {filename}')
                current_stage = None
                checkpoint_dirty = False

                def update_document(fraction, label):
                    # Оціночна частка роботи одного документа, НЕ показник стану сервера Gemini.
                    fraction = min(max(float(fraction), 0.0), 1.0)
                    if current_stage is not None:
                        current_stage.caption(label)
                    # Рух показує опрацювання черги, а не кількість файлів
                    # без зауважень; 100% тільки після перевірки повноти.
                    last_progress[0] = max(last_progress[0], min(.99, (index + fraction) / total_documents))
                    show_review_progress(last_progress[0], f'Документ {doc_no}/{total_documents}')

                try:
                    update_document(0.02, 'Читання документа та підготовка тексту…')
                    
                   
                    review = st.session_state.batch_reviews.get(key)

                    # Відновлення попередньої перевірки з Google Drive
                    if review is None:
                        try:
                            saved_review = load_review_progress(key)

                            if (
                                isinstance(saved_review, dict)
                                and saved_review.get("name") == filename
                                and saved_review.get("subject") == subject
                                and saved_review.get("grade") == grade
                                and isinstance(saved_review.get("chunks"), list)
                                and isinstance(saved_review.get("results"), dict)
                                and isinstance(saved_review.get("visual_results"), dict)
                            ):
                                review = saved_review
                                st.session_state.batch_reviews[key] = review

                                log_event(
                                    f"{filename}: відновлено попередні результати "
                                    "з Google Drive.",
                                    "success",
                                )

                        except Exception as exc:
                            log_event(
                                "Не вдалося завантажити контрольну точку: "
                                f"{type(exc).__name__}: {exc}",
                                "warning",
                            )

                    # Якщо попередніх результатів немає,
                    # створюємо нову перевірку документа
                    if review is None:
                        blocks, links = extract_document(doc['file'])
                        chunks = build_chunks(blocks)
                        findings, _ = analyze(blocks, links)

                        review = {
                            'name': filename,
                            'subject': subject,
                            'grade': grade,
                            'kind': kind,
                            'lesson_title': lesson_title.strip(),
                            'chunks': chunks,
                            'results': {},
                            'heuristic_findings': findings,
                            'visual_results': {},
                            'visual_notes': [],
                            'visual_total': 0,
                            'text_complete': False,
                            'visual_complete': False,
                            'errors': [],
                        }

                        st.session_state.batch_reviews[key] = review

                    prior_flags = (review.get('text_complete'), review.get('visual_complete'), tuple(review.get('visual_limitations') or []))
                    prior_metadata = (review.get('lesson_title'), review.get('tz_volume'))

                    # Очищаємо помилки попереднього запуску
                    # та оновлюємо назву уроку
                    review['errors'] = []
                    review['lesson_title'] = lesson_title.strip()

                  
                    # Фактичний обсяг файлу визначається програмно, без Gemini.
                    if review_mode != "content":
                        file_bytes = doc['file'].getvalue()
                        component = doc.get('component')
                        if component in CORE_COMPONENTS:
                            review['tz_volume'] = check_file_volume(
                                filename, file_bytes, component=component,
                            )
                        else:
                            review['tz_volume'] = {
                                'extent': count_extent(filename, file_bytes),
                                'checks': [],
                                'note': 'Тип матеріалу для перевірки ТЗ ще не визначено.',
                            }

                        log_event(
                            f"Обсяг файлу: {review['tz_volume']['extent']['count']} "
                            f"{review['tz_volume']['extent']['unit']}; "
                            f"формат {review['tz_volume']['extent']['format']}."
                            if review['tz_volume']['extent']['count'] is not None
                            else 'Точну кількість сторінок DOCX не встановлено.',
                            'info',
                        )

                    else:
                        review.pop("tz_volume", None)

                    file_bytes = None
                    # Індекс прив'язаний до SHA-256, режиму, предмета та класу.
                    # Повністю завершений файл не декодуємо вдруге лише заради
                    # повторного показу звіту; неповні результати не пропускаємо.
                    if (review.get('text_complete') and review.get('visual_complete')
                            and not review.get('visual_limitations')
                            and bool(review['chunks'])
                            and len(review['results']) == len(review['chunks'])
                            and review.get('visual_total', 0) > 0
                            and len(review.get('visual_results', {})) == review['visual_total']):
                        checkpoint_dirty = prior_metadata != (review.get('lesson_title'), review.get('tz_volume'))
                        update_document(1.0, 'Використано завершену перевірку')
                        log_event('Відновлено завершену перевірку без повторного аналізу тексту й зображень.', 'success')
                        continue
                    total_text = len(review['chunks'])
                    total_saved = len(review['results'])
                    log_event(f'Текст: {total_saved}/{total_text} частин уже збережено.')

                    def save_partial_ai():
                        try:
                            save_review_progress(key, review)
                            log_event("Проміжний успішний етап ШІ збережено в Google Drive.", "success")
                        except Exception as exc:
                            log_event(f"Не вдалося зберегти проміжний етап: {type(exc).__name__}: {exc}", "warning")

                    def text_notice(event, attempt, maximum, error):
                        if event == 'request':
                            label = (f'Очікування ШІ: текстова частина {chunk_no}/{total_text}, '
                                     f'спроба {attempt}/{maximum}…')
                            update_document(0.05 + 0.57 * (len(review['results']) / max(total_text, 1)), label)
                            log_event(label)
                        elif event == 'route':
                            log_event(str(error))
                        elif event == 'retry':
                            show_review_progress(last_progress[0], 'Очікування відновлення ШІ')
                            log_event(f'Gemini не відповів успішно ({error}). '
                                      f'Повторна спроба {attempt + 1}/{maximum} після паузи.', 'warning')
                        elif event == 'failed':
                            log_event(f'Запит до ШІ не завершився: {error}', 'error')
                        elif event == 'success':
                            log_event(f'ШІ відповів на текстову частину {chunk_no}/{total_text}.', 'success')

                    for chunk in review['chunks']:
                        ckey = str(chunk['number'])
                        chunk_no = chunk['number']
                        if ckey in review['results']:
                            continue
                       
                        fingerprint = text_fingerprint(chunk)
                        cached_result = text_result_cache.get(fingerprint)

                        if cached_result:
                            result = cached_result
                            log_event(
                                f'Текстова частина {chunk_no}: '
                                'використано збережений результат без Gemini.',
                                'success',
                            )
                        else:
                            # Кеш лише поточного незавершеного фрагмента:
                            # стадія 1 не повторюється після збою стадії 2.
                            pending_stages = review.setdefault('ai_stage_pending', {}).setdefault(ckey, {})
                            checkpoint_dirty = True
                            result = review_text_with_retry(
                                chunk,
                                subject,
                                grade,
                                api_key,
                                notify=text_notice,
                                stage_cache=pending_stages,
                                stage_checkpoint=save_partial_ai,
                            )

                        review['results'][ckey] = {
                            'location': chunk['location'],
                            'answer': result['answer'],
                            'model': result.get('model', ''),
                        }

                        text_result_cache[fingerprint] = (
                            review['results'][ckey]
                        )
                        # Повний результат уже в review['results']; не роздуваємо checkpoint.
                        review.get('ai_stage_pending', {}).pop(ckey, None)
                        
                        checkpoint_dirty = True
                        # Завжди зберігаємо нову успішну відповідь Gemini.
                        # Для копії з кешу об'єднуємо запис із наступним запитом або фіналом документа.
                        if not cached_result:
                            try:
                                save_review_progress(key, review)
                                checkpoint_dirty = False
                                log_event(f"Текстова частина {chunk_no}: результат збережено в Google Drive.", "success")
                            except Exception as exc:
                                log_event(f"Не вдалося зберегти контрольну точку: {type(exc).__name__}: {exc}", "warning")

                        update_document(0.05 + 0.57 * (len(review['results']) / max(total_text, 1)),
                                        f'Текст перевірено: {len(review["results"])}/{total_text} частин')
                    review['text_complete'] = bool(total_text) and len(review['results']) == total_text
                    if not review['chunks']:
                        review['errors'].append('Текст не витягнуто; можливо, це сканований PDF.')
                        log_event('Текст із документа не витягнуто; перевіряємо можливість візуального аналізу.', 'warning')

                    update_document(0.65, 'Підготовка зображень, графіків і слайдів…')
                    
                    # Кеш візуальних результатів у поточному сеансі.
                    if 'visual_cache' not in st.session_state:
                        st.session_state.visual_cache = {}

                    def visual_fingerprint(item):
                        digest = hashlib.sha256()
                        digest.update(str(subject).encode('utf-8'))
                        digest.update(str(grade).encode('utf-8'))
                        digest.update(item['mime_type'].encode('utf-8'))
                        digest.update(
                            item.get('context', '').encode('utf-8')
                        )
                        digest.update(item['data'])
                        return digest.hexdigest()

                    visual_items, notes = collect_visual_items(doc['file'])
                    review['visual_total'] = len(visual_items)
                    review['visual_notes'] = notes
                    total_visual = len(visual_items)
                    log_event(f'Візуальні об’єкти: {len(review["visual_results"])}/{total_visual} уже перевірено.')

                    def visual_notice(event, attempt, maximum, error):
                        if event == 'request':
                            label = (f'Очікування ШІ: візуальний пакет до об’єкта '
                                     f'{visual_no}/{total_visual}, спроба {attempt}/{maximum}…')
                            update_document(0.65 + 0.30 * (len(review['visual_results']) / max(total_visual, 1)), label)
                            log_event(label)
                        elif event == 'route':
                            log_event(str(error))
                        elif event == 'retry':
                            show_review_progress(last_progress[0], 'Очікування відновлення ШІ')
                            log_event(f'Помилка Gemini ({error}). '
                                      f'Повторна спроба {attempt + 1}/{maximum} після паузи.', 'warning')
                        elif event == 'failed':
                            log_event(f'Візуальний аналіз не завершився: {error}', 'error')
                        elif event == 'success':
                            log_event(f'ШІ відповів на візуальний пакет (до {visual_no}/{total_visual}).', 'success')

                    # Групуємо ще не перевірені зображення по два: менше HTTP-запитів
                    # без вилучення жодного зображення чи змішування висновків.
                   
                    remaining = []

                    for item in visual_items:
                        if item['id'] in review['visual_results']:
                            continue

                        fingerprint = visual_fingerprint(item)
                        cached = st.session_state.visual_cache.get(
                            fingerprint
                        )

                        if cached is not None:
                            review['visual_results'][item['id']] = {
                                'location': item['location'],
                                **cached,
                            }
                            checkpoint_dirty = True
                            log_event(
                                f"{item['location']}: використано кеш "
                                'без запиту до Gemini.',
                                'success',
                            )
                        else:
                            remaining.append(item)

                    for offset in range(0, len(remaining), 2):
                        batch = remaining[offset:offset + 2]
                        visual_no = min(total_visual,
                                        len(review['visual_results']) + len(batch))
                        log_event(f'Візуальний пакет: {len(batch)} зображення; '
                                  f'перевірено {len(review["visual_results"])}/{total_visual}.')
                        checkpoint_dirty = True
                        batch_results = review_visual_with_retry(
                            batch, subject, grade, api_key, notify=visual_notice,
                            visual_cache=review.setdefault('ai_visual_pending', {}),
                            partial_checkpoint=save_partial_ai,
                        )
                        for item in batch:
                            review['visual_results'][item['id']] = {
                                'location': item['location'], **batch_results[item['id']],
                            }
                          
                            fingerprint = visual_fingerprint(item)
                            st.session_state.visual_cache[fingerprint] = (
                                batch_results[item['id']]
                            )
                            
                        checkpoint_dirty = True
                        try:
                            save_review_progress(key, review)
                            checkpoint_dirty = False
                            log_event(
                                "Візуальний пакет збережено "
                                "в Google Drive.",
                                "success",
                            )
                        except Exception as exc:
                            log_event(
                                "Не вдалося зберегти візуальний пакет: "
                                f"{type(exc).__name__}: {exc}",
                                "warning",
                            )


                        
                        visual_calls += len(batch)
                        update_document(0.65 + 0.30 * (len(review['visual_results']) / max(total_visual, 1)),
                                        f'Зображення перевірено: {len(review["visual_results"])}/{total_visual}')

                    
                    # Завершеність аналізу отриманих візуальних об'єктів.
                    review['visual_complete'] = (
                        len(review['visual_results']) == len(visual_items)
                    )

                    if review['visual_complete'] and review.get('ai_visual_pending'):
                        review.pop('ai_visual_pending', None)
                        checkpoint_dirty = True
                    # Окремо фіксуємо обмеження повноти перевірки.
                    review['visual_limitations'] = [
                        str(note) for note in notes
                        if any(
                            marker in str(note).lower()
                            for marker in (
                                'пропущено',
                                'не підтримано',
                                'не візуалізовано',
                            )
                        )
                    ]

                    if not visual_items:
                        review['visual_complete'] = False
                        review['errors'].append(
                            'Візуальні об’єкти для аналізу не отримано. '
                            'Потрібна перевірка причин.'
                        )

                    elif not review['visual_complete']:
                        review['errors'].append(
                            'Візуальна перевірка отриманих об’єктів '
                            'не завершена; можна продовжити.'
                        )

                    if review['visual_limitations']:
                        log_event(
                            'Є обмеження повноти візуальної перевірки: '
                            + '; '.join(review['visual_limitations']),
                            'warning',
                        )

                    checkpoint_dirty = checkpoint_dirty or prior_flags != (review.get('text_complete'), review.get('visual_complete'), tuple(review.get('visual_limitations') or []))
                    update_document(1.0 if review['text_complete'] and review['visual_complete'] and not review.get('visual_limitations') else 0.95, 'Підготовка результатів…')
                    log_event(f'Документ {doc_no}: текст {len(review["results"])}/{total_text}; '
                              f'зображення {len(review["visual_results"])}/{total_visual}.', 'success')
                except Exception as exc:
                    review = st.session_state.batch_reviews.get(key)
                    if review is not None:
                        review['errors'].append(f'{type(exc).__name__}: {exc}')
                    run_had_errors = True
                    router_paused = isinstance(exc, AIRouterPaused)
                    log_event(f'Помилка для {filename}: {type(exc).__name__}: {exc}', 'error')
                    if current_stage is not None:
                        current_stage.caption('Документ призупинено')
                    if isinstance(exc, (GeminiQuotaPaused, AIRouterError)) or any(f'HTTP {code}' in str(exc) for code in (401, 403, 404, 429, 500, 502, 503, 504)) or "з'єднатися з Gemini" in str(exc):
                        log_event('Пакет призупинено через недоступність ШІ; '
                                  'успішні частини збережено.', 'warning')
                        break
                finally:
                    file_bytes = None
                    if checkpoint_dirty:
                        final_review = st.session_state.batch_reviews.get(key)
                        if final_review is not None:
                            try:
                                save_review_progress(key, final_review)
                            except Exception as exc:
                                log_event(f"Не вдалося зберегти фінальну контрольну точку: {exc}", "warning")
                    elapsed_doc = int(time.monotonic() - document_started)
                    log_event(f'Час обробки документа: {elapsed_doc} с.')

            all_complete = all(
                st.session_state.batch_reviews.get(k, {}).get('text_complete') and
                st.session_state.batch_reviews.get(k, {}).get('visual_complete') and
                not st.session_state.batch_reviews.get(k, {}).get('visual_limitations')
                for k in active_keys
            )
            if run_had_errors:
                show_review_progress(last_progress[0], 'Пауза: доступні моделі вичерпано' if router_paused else 'Перевірку призупинено')
                show_resume_button()
                run_status.update(label='Перевірка призупинена: є помилки API або файлів',
                                  state='error', expanded=False)
                st.warning('Деталі доступні в налаштуваннях → Діагностика системи. Успішні частини залишено в сесії, '
                           'їх не потрібно перевіряти повторно.')
            elif all_complete and not upload_notes:
                show_review_progress(1.0, 'Перевірку завершено')
                run_status.update(label='Комплексну перевірку пакета завершено',
                                  state='complete', expanded=False)
            else:
                show_review_progress(last_progress[0], 'Частковий результат')
                show_resume_button()
                run_status.update(label='Пакет опрацьовано частково', state='error', expanded=False)
                st.warning('Частина роботи залишилася незавершеною. '
                           'Наявні результати доступні в поточній сесії; можна продовжити перевірку.')

if not any(ss.batch_reviews.get(k) for k in active_keys):
    st.stop()
st.header("Результати перевірки")
if documents:
    combined = []
    downloadable = {}
    for doc, key in zip(documents, active_keys):
        review = st.session_state.batch_reviews.get(key)
        if not review:
            continue
        with reports_panel, st.expander(doc['name'],expanded=False):
            volume = review.get('tz_volume')
            if volume:
                extent = volume.get('extent', {})
                count = extent.get('count')
                unit = extent.get('unit', '')
                if count is not None:
                    st.info(f'Фактичний обсяг документа: {count} {unit}')
                else:
                    st.warning('Точну кількість сторінок не встановлено.')
            else:
                st.warning('Підрахунок сторінок ще не виконано для цього документа.')
            
            # Результати перевірки обсягу за конкретними пунктами ТЗ.
            
            # Результати перевірки обсягу за пунктами ТЗ.
            if volume:
                checks = volume.get('checks') or []

                if checks:
                    st.markdown('**Відповідність обсягу вимогам ТЗ**')

                    rows = []
                    for check in checks:
                        rows.append({
                            'Пункт ТЗ': check.get('clause', ''),
                            'Вимога ТЗ': check.get('requirement', ''),
                            'Фактичний обсяг': check.get('count', ''),
                            'Результат': check.get('status', ''),
                            'Обґрунтування': check.get('explanation', ''),
                        })

                    st.dataframe(
                        rows,
                        use_container_width=True,
                        hide_index=True,
                    )

                    if any(
                        check.get('status') == 'грубе порушення'
                        for check in checks
                    ):
                        st.error(
                            'Виявлено грубе порушення вимоги ТЗ '
                            'щодо мінімального обсягу.'
                        )

                elif volume.get('note'):
                    st.caption(volume['note'])

            st.subheader(doc['name'])
            
            # Підготовка даних другого звіту за ТЗ.
            tz_report = build_tz_report(review)

            with st.expander('Звіт № 2 — відповідність ТЗ (попередній перегляд)'):
                st.caption(
                    'Наразі реалізовано лише перевірку обсягу. '
                    'Інші вимоги ТЗ ще не перевірено.'
                )
                st.markdown(f"**{tz_report['title']}**")

                for section in tz_report['sections']:
                    st.markdown(f"**{section['heading']}**")
                    for paragraph in section['paragraphs']:
                        if isinstance(paragraph, dict):
                            for label, value in paragraph.items():
                                st.write(f'{label}: {value}')
                        else:
                            st.write(paragraph)

            if review.get('errors'):
                st.warning('Є обмеження перевірки. Деталі — у звіті та діагностиці.')
            report = render_report(review)
            downloadable[doc['name']] = report
            show_step(4 if not upload_notes and all(ss.batch_reviews.get(k, {}).get('text_complete') and ss.batch_reviews.get(k, {}).get('visual_complete') and not ss.batch_reviews.get(k, {}).get('visual_limitations') for k in active_keys) else 3)
            st.download_button(f'Завантажити звіт: {doc["name"]}',
                               data=report.encode('utf-8'),
                               file_name=doc['name'].rsplit('/', 1)[-1] + '.review.md',
                               mime='text/markdown', key='dl_' + hashlib.md5(key.encode()).hexdigest())
            combined.append(f'# Файл: {doc["name"]}\n\n{report}')
    
    if combined:
        # Наявний зведений звіт за всіма файлами.
        st.download_button(
            'Завантажити зведений звіт за всіма файлами',
            data='\n\n---\n\n'.join(combined).encode('utf-8'),
            file_name='batch_expert_review.md',
            mime='text/markdown',
        )

        if review_mode != "content":
          with reports_panel:
            # Уніфікований Excel-звіт за наявними локальними результатами.
            matrix_rows = []
            for doc, key in zip(documents, active_keys):
                saved_review = ss.batch_reviews.get(key) or {}
                matrix_rows.append({'name':doc['name'],'component':doc.get('component'),
                    'lesson_number':doc.get('lesson_number'),'lesson_title':doc.get('lesson_title',''),
                    'volume':saved_review.get('tz_volume') or {},
                    'expert_complete':bool(saved_review.get('text_complete') and saved_review.get('visual_complete') and not saved_review.get('visual_limitations')),
                    'error':'; '.join(saved_review.get('errors',[])) if saved_review.get('errors') else None})
            matrix_extras, matrix_notes = archive_extra_inventory(mode, uploads, file_fingerprint)
            st.download_button('Завантажити таблиці ТЗ (Excel)',
                data=structured_report(matrix_rows, list(upload_notes)+matrix_notes, subject=subject.strip(), grade=grade,
                                       extra_files=matrix_extras, lesson_title=lesson_title, ai_mode=True),
                file_name='technical_review.xlsx',
                mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                key='download_tz_matrix_full')
            # Підготовка двох окремих звітів за уроком.
            lesson_name = lesson_title.strip() or 'Урок без зазначеної назви'

            expert_parts = [
                '# Комплексна перевірка навчальних матеріалів',
                f'**Урок:** {lesson_name}',
                f'**Предмет:** {subject}',
                f'**Клас:** {grade}',
                '**Статус:** Попередня перевірка ШІ',
            ]
            expert_parts.extend(combined)

            technical_parts = [
                '# Перевірка відповідності технічному завданню',
                f'**Урок:** {lesson_name}',
                f'**Предмет:** {subject}',
                f'**Клас:** {grade}',
                '**Статус:** Часткова перевірка вимог ТЗ',
            ]

            for doc, key in zip(documents, active_keys):
                review = st.session_state.batch_reviews.get(key)
                if not review:
                    continue

                technical_parts.append(f"## Файл: {doc['name']}")

                component_labels = {
                    'worksheet': 'Робочий аркуш учнівства',
                    'presentation': 'Презентація',
                    'teacher_guide': 'Посібник учителя',
                }

                component = doc.get('component')
                technical_parts.append(
                    f"**Тип матеріалу:** "
                    f"{component_labels.get(component, 'Не визначено')}"
                )

                tz_report = build_tz_report(review)

                for section in tz_report['sections']:
                    technical_parts.append(
                        f"### {section['heading']}"
                    )

                    for paragraph in section['paragraphs']:
                        if isinstance(paragraph, dict):
                            for label, value in paragraph.items():
                                technical_parts.append(
                                    f"**{label}:** {value}"
                                )
                    
                        else:
                            technical_parts.append(str(paragraph))

            # Кнопки формування двох звітів за уроком.
            st.markdown('### Звіти за уроком')

            st.download_button(
                'Звіт № 1 — комплексна перевірка уроку',
                data='\n\n'.join(expert_parts).encode('utf-8'),
                file_name='lesson_expert_report.md',
                mime='text/markdown',
                key='download_lesson_expert',
            )

            st.download_button(
                'Звіт № 2 — відповідність ТЗ',
                data='\n\n'.join(technical_parts).encode('utf-8'),
                file_name='lesson_tz_report.md',
                mime='text/markdown',
                key='download_lesson_tz',
            )
        
            # Збереження двох звітів уроку в Google Drive
            st.markdown("### Збереження в Google Drive")

            expert_text = "\n\n".join(expert_parts)
            technical_text = "\n\n".join(technical_parts)

            save_key = hashlib.sha256(
                (
                    str(st.user.get("email", ""))
                    + "\0" + subject
                    + "\0" + str(grade)
                    + "\0" + lesson_name
                    + "\0" + expert_text
                    + "\0" + technical_text
                ).encode("utf-8")
            ).hexdigest()

            if "saved_google_reports" not in st.session_state:
                st.session_state.saved_google_reports = {}

            saved = st.session_state.saved_google_reports.setdefault(
                save_key, {}
            )

            if st.button(
                "Зберегти два звіти в Google Drive",
                key="save_reports_google"
            ):
                if not subject.strip() or not lesson_title.strip():
                    st.error(
                        "Спочатку вкажіть навчальний предмет "
                        "і назву або номер уроку."
                    )
                else:
                    try:
                        access_token = st.user.tokens.get("access")

                        if not access_token:
                            raise ValueError(
                                "Google access token недоступний."
                            )

                        credentials = Credentials(
                            token=access_token
                        )

                        root_id = st.secrets[
                            "google_drive"
                        ]["root_folder_id"]

                        if "folder_id" not in saved:
                            saved["folder_id"] = create_lesson_folders(
                                credentials,
                                root_id,
                                subject.strip(),
                                grade,
                                lesson_title.strip(),
                            )

                        folder_id = saved["folder_id"]

                        metadata = {
                            "Предмет": subject,
                            "Клас": str(grade),
                            "Урок": lesson_name,
                        }

                        expert_report = {
                            "title": "Звіт № 1 — комплексна перевірка",
                            "metadata": metadata,
                            "sections": [
                                {
                                    "heading": "Результати перевірки",
                                    "paragraphs": expert_parts,
                                }
                            ],
                        }

                        technical_report = {
                            "title": "Звіт № 2 — відповідність ТЗ",
                            "metadata": metadata,
                            "sections": [
                                {
                                    "heading": "Перевірені вимоги",
                                    "paragraphs": technical_parts,
                                }
                            ],
                        }

                        if "expert" not in saved:
                            saved["expert"] = create_google_report(
                                credentials, folder_id, expert_report
                            )

                        if "technical" not in saved:
                            saved["technical"] = create_google_report(
                                credentials, folder_id, technical_report
                            )

                        st.success(
                            "Обидва звіти збережено в Google Drive."
                        )

                    except Exception as exc:
                        st.error(
                            "Помилка збереження: "
                            f"{type(exc).__name__}: {exc}"
                        )

            if saved.get("expert"):
                st.link_button(
                    "Відкрити звіт № 1",
                    saved["expert"]
                )

            if saved.get("technical"):
                st.link_button(
                    "Відкрити звіт № 2",
                    saved["technical"]
                )



else:
    st.caption('Завантажте матеріали, щоб запустити перевірку.')
