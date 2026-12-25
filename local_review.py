"""Доказова локальна перевірка структури навчальних матеріалів.

Без зовнішніх мережевих запитів і ШІ; словник, OCR і граматика — локальні за наявності відповідних інструментів.
Підтверджується присутність елемента та його видимий вміст, а не якість
педагогічного/наукового змісту. Невиявлення ознаки не означає її відсутність.
Формат, обсяг, шрифт і пропорції залишаються у чинних модулях ТЗ.
"""
from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from io import BytesIO
from pathlib import PurePosixPath
from urllib.parse import urlsplit
from zipfile import ZipFile
from xml.etree import ElementTree as ET

from ukrainian_language_review import review_language, review_version, ocr_available, ocr_image

LOCAL_REVIEW_VERSION = "local-structure-v3-" + review_version()
MAX_XML_BYTES = 32 * 1024 * 1024

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
DGM = "http://schemas.openxmlformats.org/drawingml/2006/diagram"

TEACHER = (
    "Мета", "Очікувані результати", "Теоретичне ядро", "Покроковий дизайн уроку",
    "Рекомендовані джерела та ресурси", "Методичні акценти", "Система оцінювання",
    "Диференціація", "Рефлексія", "Додатки", "Методичне забезпечення роботи вчителя",
)
WORKSHEET = (
    "Типи завдань", "Рівні складності", "Поля відповідей", "Рефлексія",
    "Глосарій", "Призначення",
)
PRESENTATION = ("Візуалізація ключових моментів", "Підтримка заняття / відеоуроку")

@dataclass
class Block:
    location: str
    text: str

@dataclass
class Extracted:
    blocks: list[Block] = field(default_factory=list)
    links: list[tuple[str, str]] = field(default_factory=list)
    images: int = 0
    diagrams: int = 0
    blank_cells: int = 0
    units: int = 0
    textless_units: list[int] = field(default_factory=list)
    limitations: list[str] = field(default_factory=list)


def _normal(text):
    return " ".join(unicodedata.normalize("NFC", str(text)).replace("\u00ad", "").split())



def detect_material_component(filename):
    """Classify only a clear filename/folder signal; original path is never modified."""
    def normalize(value):
        value = unicodedata.normalize("NFC", str(value)).casefold()
        value = re.sub(r"[_\-–—]+", " ", value)
        return " ".join(value.split())
    parts = str(filename).replace(chr(92), "/").split("/")
    folders = [normalize(x) for x in parts[:-1]]
    if any(x.startswith(("допоміжні файли", "додаткові матеріали", "допоміжні матеріали",
                         "additional files", "auxiliary")) for x in folders):
        return "auxiliary"
    name = normalize(parts[-1])
    if re.search(r"\bробоч(?:ий|ого|ому|і)\s+(?:аркуш\w*|зошит\w*)\b|\bworksheet\b", name):
        return "worksheet"
    if re.search(r"\b(?:учительський|учительськ\w*|вчительський|методичний)\s+посібник"
                 r"|\bпосібник\s+(?:для\s+)?(?:вчител\w*|учител\w*)\b"
                 r"|\b(?:навчально\s+)?методичні\s+матеріали\s+для\s+(?:вчител\w*|учител\w*)\b"
                 r"|\bteacher\s+guide\b|\bконспект\b", name):
        return "teacher_guide"
    if name.endswith((".pptx", ".pptx.pdf")) or any(x in name for x in ("презентац", "presentation", "слайди")):
        return "presentation"
    return None

def _q(ns, name):
    return f"{{{ns}}}{name}"


def _root(z, name):
    info = z.getinfo(name)
    if info.file_size > MAX_XML_BYTES:
        raise ValueError(f"XML-частина завелика для локальної перевірки: {name}")
    return ET.fromstring(z.read(info))


def _paragraph_text(p, namespace):
    # Never repeat text from an embedded nested paragraph (Word text boxes).
    def walk(node):
        for child in node:
            if child.tag == _q(namespace, "p"):
                continue
            if child.tag == _q(namespace, "t"):
                yield child.text or ""
            elif child.tag in (_q(namespace, "tab"), _q(namespace, "br")):
                yield "\n" if child.tag.endswith("}br") else "\t"
            else:
                yield from walk(child)
    return "".join(walk(p))


def _add(out, location, text):
    for n, line in enumerate(str(text).splitlines(), 1):
        if line.strip():
            out.blocks.append(Block(location if n == 1 else f"{location}, рядок {n}", line.strip()))


def _rels(z, path):
    if path not in z.namelist():
        return []
    root = _root(z, path)
    return list(root.findall(_q(REL, "Relationship")))


def _hyperlinks(z, path, out, label):
    for rel in _rels(z, path):
        if rel.get("Type", "").endswith("/hyperlink") and rel.get("TargetMode", "").lower() == "external":
            out.links.append((label, rel.get("Target", "")))


def _docx(raw):
    out = Extracted()
    with ZipFile(BytesIO(raw)) as z:
        root = _root(z, "word/document.xml")
        body = root.find(_q(W, "body"))
        if body is None:
            raise ValueError("Не знайдено основної частини DOCX.")
        for i, p in enumerate(body.iter(_q(W, "p")), 1):
            _add(out, f"Абзац XML {i}", _paragraph_text(p, W))
        for cell in body.iter(_q(W, "tc")):
            if not any((t.text or "").strip() for t in cell.iter(_q(W, "t"))):
                out.blank_cells += 1
        out.images = sum(1 for e in body.iter() if e.tag.endswith("}blip") or e.tag.endswith("}imagedata"))
        out.diagrams = sum(1 for e in body.iter() if e.tag in (_q(C, "chart"), _q(DGM, "relIds")))
        _hyperlinks(z, "word/_rels/document.xml.rels", out, "Основна частина DOCX, гіперпосилання")
    out.limitations.append("DOCX: основна частина, таблиці й доступний текст текстових полів; колонтитули, примітки, зміни редактора, відповідність верстки PDF та зображення не враховуються саме в структурному аналізі.")
    return out


def _pptx(raw):
    import posixpath
    out = Extracted()
    with ZipFile(BytesIO(raw)) as z:
        root = _root(z, "ppt/presentation.xml")
        rels = {r.get("Id"): r for r in _rels(z, "ppt/_rels/presentation.xml.rels")}
        slides = root.find(_q(P, "sldIdLst"))
        if slides is None:
            raise ValueError("Не знайдено список слайдів.")
        for i, slide in enumerate(slides, 1):
            rel = rels.get(slide.get(_q(R, "id")))
            if rel is None or rel.get("TargetMode") == "External" or not rel.get("Type", "").endswith("/slide"):
                raise ValueError(f"Слайд {i}: пошкоджений зв’язок PPTX.")
            target = rel.get("Target", "")
            path = posixpath.normpath(target.lstrip("/") if target.startswith("/") else posixpath.join("ppt", target))
            if not path.startswith("ppt/slides/"):
                raise ValueError(f"Слайд {i}: некоректна внутрішня адреса.")
            tree = _root(z, path)
            before = len(out.blocks)
            for n, p in enumerate(tree.iter(_q(A, "p")), 1):
                _add(out, f"Слайд {i}, абзац {n}", _paragraph_text(p, A))
            if len(out.blocks) == before:
                out.textless_units.append(i)
            out.images += sum(1 for _ in tree.iter(_q(P, "pic")))
            out.diagrams += sum(1 for e in tree.iter() if e.tag in (_q(C, "chart"), _q(DGM, "relIds")))
            link_path = posixpath.join(posixpath.dirname(path), "_rels", posixpath.basename(path) + ".rels")
            _hyperlinks(z, link_path, out, f"Слайд {i}, гіперпосилання")
            out.units += 1
    out.limitations.append("PPTX: текст, картинки, діаграми та SmartArt за структурою файла; майстер-слайди, нотатки, анімації, векторні фігури, читабельність і зміст зображень не експертизовано.")
    return out


def _pdf(raw):
    import pymupdf
    out = Extracted()
    with pymupdf.open(stream=raw, filetype="pdf") as pdf:
        if pdf.needs_pass:
            raise ValueError("PDF захищений паролем.")
        out.units = len(pdf)
        for n, page in enumerate(pdf, 1):
            text = page.get_text("text", sort=True)
            _add(out, f"Сторінка PDF {n}", text)
            if not text.strip():
                out.textless_units.append(n)
            out.images += len(page.get_images(full=True))
            for link in page.get_links():
                if link.get("uri"):
                    out.links.append((f"Сторінка PDF {n}, гіперпосилання", str(link["uri"])))
    out.limitations.append("PDF: текстовий шар та перелік растрових зображень; векторна графіка й оформлення не оцінювалися. OCR, якщо доступний, виконується окремо для мовної перевірки.")
    return out


# Заголовки шукаються лише на початку рядка, з допустимим номером/маркером.
# Сам заголовок без тексту не є доказом виконання критерію.
HEADINGS = {
    "Мета": r"мета(?:\s+(?:уроку|заняття|навчання))?|ціл[іь](?:\s+уроку)?",
    "Очікувані результати": r"очікувані\s+(?:навчальні\s+)?результати(?:\s+навчання)?|результати\s+навчання|після\s+уроку\s+учн[іи]",
    "Теоретичне ядро": r"теоретичне\s+ядро|теоретичн(?:а\s+частина|ий\s+матеріал)|(?:основні|ключові)\s+поняття(?:\s+уроку)?|інформаційний\s+блок|теоретичний\s+блок",
    "Покроковий дизайн уроку": r"покроковий\s+дизайн\s+уроку|хід\s+уроку(?:\s*\(\s*\d+\s*хв\s*\))?|структура\s+уроку|план\s+уроку|етапи\s+уроку|дизайн\s+уроку",
    "Рекомендовані джерела та ресурси": r"(?:рекомендовані\s+)?джерела(?:\s+та\s+ресурси)?|список\s+(?:використаних\s+)?(?:джерел|літератури)|використані\s+джерела|бібліографія|ресурси\s+для\s+вчител[яів]",
    "Методичні акценти": r"методичні\s+(?:акценти|поради|рекомендації|коментарі)|методичний\s+коментар|поради\s+вчител[юеві]",
    "Система оцінювання": r"(?:система|критерії|інструменти|прийоми)\s+оцінювання|формувальне\s+оцінювання|оцінювання(?:\s+результатів)?|самооцінювання",
    "Диференціація": r"диференціація(?:\s+навчання)?|варіанти\s+диференціації|диференційовані\s+завдання|адаптація\s+завдань|підтримка\s+учнівства",
    "Рефлексія": r"рефлексія(?:\s+уроку)?|підсумкова\s+рефлексія|рефлексійні\s+запитання",
    "Додатки": r"додат(?:ок|ки)(?:\s+(?:№\s*)?[0-9А-ЯІЇЄA-Z]+)?",
    "Методичне забезпечення роботи вчителя": r"методичне\s+забезпечення(?:\s+роботи\s+вчителя)?|рекомендації\s+(?:для\s+)?вчител[яюів]|інструкція\s+для\s+вчителя|підготовка\s+до\s+уроку",
    "Глосарій": r"глосарій|словник\s+термінів|словничок|ключові\s+терміни",
    "Рівні складності": r"рівні\s+складності|диференційовані\s+завдання",
    "Призначення": r"самостійна\s+робота(?:\s+учнівства)?|інструкція\s+для\s+учн[іяів]|завдання\s+для\s+самостійної\s+роботи",
}
PREFIX = r"^\s*(?:[•●▪◦*–—-]\s*|\d{1,2}(?:\.\d{1,2})*[.)]\s*)?"
HEAD_RE = {key: re.compile(PREFIX + r"(?:" + expr + r")\s*(?:[:–—-]\s*(?P<body>.*)|\.\s+(?P<body_period>.+)|[.?!]?\s*$)", re.I)
           for key, expr in HEADINGS.items()}
STAGE_RE = re.compile(PREFIX + r"(?:етап\s*\d+|організаційний\s+момент|актуалізація(?:\s+опорних\s+знань)?|мотивація(?:\s+навчальної\s+діяльності)?|вивчення\s+нового\s+матеріалу|основна\s+частина|практична\s+робота|закріплення(?:\s+знань)?|підбиття\s+підсумків|підсумок(?:\s+уроку)?|рефлексія|домашнє\s+завдання)\b", re.I)
URL_RE = re.compile(r"(?i)\b(?:https?://|www\.)[^\s<>«»\"']+")
QUESTION_RE = re.compile(r"\?|\b(?:обговоріть|обговори|поясніть|поясни|поділіться|поміркуй\w*|запиш\w*|оцін\w*|назв\w*|пригада\w*|заверш\w*)\b", re.I)
ACTION_RE = re.compile(r"\b(?:запропонуйте|попросіть|поясніть|вислухайте|заохочуйте|підсумуйте|організуйте|об'єднайте|об’єднайте|покажіть|зверніть\s+увагу|підготуйте|роздайте|проведіть|надайте|підтримайте|запитайте|обговоріть|учител[ьеві]|вчител[ьеві])\b", re.I)
ASSESS_RE = re.compile(r"\b(?:критері\w*|рубри\w*|самооцін\w*|взаємооцін\w*|зворотн\w+\s+зв[’']?яз\w*|бал(?:и|ів)?|оцін\w+|чекліст)\b", re.I)
DIFF_RE = re.compile(r"(?:\bрізн\w+\s+рівн\w*|\bза\s+потреби\b|\bелемент\w*\s+підтримки|\bдодатков\w+\s+(?:завдан\w*|час)|\bспрощен\w*|\bускладнен\w*|\bадапту\w*|\bучн\w*\s+(?:з\s+ООП|які\s+потребують))", re.I)
REFLECT_RE = re.compile(r"\b(?:що\s+(?:я|ви|ти)\s+(?:дізна\w*|навчи\w*|зрозум\w*|відчува\w*)|що\s+було\s+(?:складн\w*|цікав\w*|нов\w*)|що\s+(?:змінилося|залишилося\s+незрозумілим)|що\s+вдалося|як\s+я\s+можу|я\s+сьогодні\s+навчи\w*|рефлекс\w+\s+(?:запитан\w*|вправ\w*))", re.I)
DEFINITION_RE = re.compile(r"^\s*(?:[•●–—-]\s*)?[\wіїєґ’' -]{2,90}\s*(?:\s[–—-]\s|:\s)\S")
LEVELS = {
    "початковий": r"\bпочатков\w+\s+рів(?:ень|ня|ні)\b|\bрівень\s+1\b",
    "середній": r"\bсередн\w+\s+рів(?:ень|ня|ні)\b|\bрівень\s+2\b",
    "достатній": r"\bдостатн\w+\s+рів(?:ень|ня|ні)\b|\bрівень\s+3\b",
    "високий": r"\bвисок\w+\s+рів(?:ень|ня|ні)\b|\bрівень\s+4\b",
    "базовий": r"\bбазов\w+\s+рів(?:ень|ня|ні)\b",
    "поглиблений": r"\b(?:поглиблен\w+|підвищен\w+)\s+рів(?:ень|ня|ні)\b",
    "★": r"\bзавдання\s*\d+\s*\(\s*[★*]\s*\)",
    "★★": r"\bзавдання\s*\d+\s*\(\s*[★*]{2}\s*\)",
    "★★★": r"\bзавдання\s*\d+\s*\(\s*[★*]{3}\s*\)",
}
TASK_TYPES = {
    "вибір": r"\b(?:обери|оберіть|вибери|виберіть|познач(?:те)?)\b.{0,100}\b(?:відповід\w*|варіант\w*|правильн\w*)",
    "відкрита відповідь": r"\b(?:поясни|поясніть|обґрунтуй(?:те)?|сформулюй(?:те)?|опиши|опишіть|дай\s+відповідь|дайте\s+відповідь)\b",
    "відповідність": r"\b(?:установи(?:ть)?|установіть|встанови(?:ть)?|встановіть|співвіднеси(?:ть)?|співвіднесіть)\b.{0,75}\bвідповідн\w*",
    "заповнення": r"\b(?:заповни(?:ть)?|заповніть|доповни(?:ть)?|доповніть|встав(?:те)?)\b.{0,70}\b(?:таблиц\w*|пропуск\w*|речен\w*|схем\w*)",
    "практична дія": r"\b(?:намалюй(?:те)?|обчисли(?:ть)?|обчисліть|розв[’']яжи(?:ть)?|розв[’']яжіть|побудуй(?:те)?|створи(?:ть)?|створіть|досліди(?:ть)?|дослідіть)\b",
}
ANSWER_RE = re.compile(r"_{3,}|\.{4,}|\b(?:місце\s+для\s+відповід\w*|твоя\s+відповідь|ваша\s+відповідь|відповідь\s*:)", re.I)
SELF_RE = re.compile(r"\b(?:самостійно\s+(?:викона\w*|прочита\w*|дослід\w*|розв[’']яж\w*|запиш\w*)|індивідуальн\w+\s+робот\w*|самостійна\s+робота)\b", re.I)




def _words(value):
    return len(re.findall(r"[^\W\d_]+", value, re.UNICODE))


def _evidence(block, text=None):
    fragment = (block.text if text is None else text)[:500]
    # PDF extraction can contain control characters invalid in Excel XML.
    fragment = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", " ", fragment)
    return {"location": block.location, "fragment": fragment}


def _res(status, explanation, evidence=()):
    return {"status": status, "explanation": explanation, "evidence": list(evidence)[:8]}


def _yes(explanation, hits):
    return _res("Так (наявність підтверджено)", explanation, hits)


def _partial(explanation, hits=()):
    return _res("Частково", explanation, hits)


def _unknown(explanation):
    return _res("Не підтверджено", explanation)


def _find(blocks, pattern, limit=8, min_words=0):
    rx = re.compile(pattern, re.I) if isinstance(pattern, str) else pattern
    return [_evidence(b) for b in blocks if _words(b.text) >= min_words and rx.search(_normal(b.text))][:limit]


def _sections(blocks):
    found = {key: [] for key in HEADINGS}
    all_matches = []
    for block in blocks:
        text = _normal(block.text)
        all_matches.append({key: m for key, rx in HEAD_RE.items() if (m := rx.match(text))})
    for i, hits in enumerate(all_matches):
        for key, m in hits.items():
            inline = (m.group("body") or m.group("body_period") or "").strip()
            content = [Block(blocks[i].location, inline)] if inline else []
            for j in range(i+1, min(i+9, len(blocks))):
                if all_matches[j] or (STAGE_RE.search(_normal(blocks[j].text)) and key != "Покроковий дизайн уроку"):
                    break
                # PDF/slide extract may mix separate sections; never cross slide boundaries.
                if blocks[i].location.startswith("Слайд ") and blocks[j].location.split(",")[0] != blocks[i].location.split(",")[0]:
                    break
                content.append(blocks[j])
            found[key].append((blocks[i], content))
    return found


def _section_result(sections, key, *, words=5, signal=None):
    hits = sections.get(key, [])
    weak = []
    for heading, body in hits:
        weak.append(_evidence(heading))
        text = " ".join(_normal(b.text) for b in body)
        if _words(text) >= words and (signal is None or signal.search(text)):
            actual = [_evidence(b) for b in body if b.text.strip()][:4]
            return _yes(f"Розпізнано розділ «{key}» і текст після заголовка. Оцінено лише структурну наявність.", [_evidence(heading), *actual])
    if weak:
        return _partial(f"Знайдено назву «{key}», але достатній текст або потрібну ознаку не підтверджено.", weak)
    return _unknown(f"Явний розділ «{key}» у доступному тексті не розпізнано; можливе інше формулювання.")


def _teacher(out, sections):
    b = out.blocks
    result = {key: _section_result(sections, key) for key in TEACHER}
    result["Очікувані результати"] = _section_result(sections, "Очікувані результати", words=4)
    result["Теоретичне ядро"] = _section_result(sections, "Теоретичне ядро", words=12)
    result["Методичні акценти"] = _section_result(sections, "Методичні акценти", words=5, signal=ACTION_RE)
    result["Методичне забезпечення роботи вчителя"] = _section_result(sections, "Методичне забезпечення роботи вчителя", words=5, signal=ACTION_RE)
    result["Система оцінювання"] = _section_result(sections, "Система оцінювання", words=5, signal=ASSESS_RE)
    result["Диференціація"] = _section_result(sections, "Диференціація", words=5, signal=DIFF_RE)
    result["Рефлексія"] = _section_result(sections, "Рефлексія", words=3, signal=QUESTION_RE)
    result["Додатки"] = _section_result(sections, "Додатки", words=5)

    # Distinct named lesson stages with at least some text, or numbered actions within the lesson plan.
    stages = []
    seen = set()
    for idx, block in enumerate(b):
        m = STAGE_RE.match(_normal(block.text))
        if not m:
            continue
        key = _normal(m.group()).casefold()
        suffix = _normal(block.text)[m.end():].strip(" .:–—-")
        after = b[idx+1] if idx+1 < len(b) else None
        if _words(suffix) >= 3 or (after and not STAGE_RE.match(_normal(after.text))
                  and not any(rx.match(_normal(after.text)) for rx in HEAD_RE.values()) and _words(after.text)>=4):
            if key not in seen:
                seen.add(key)
                stages.append(_evidence(block))
                if after and _words(suffix)<3:
                    stages.append(_evidence(after))
    numbered = []
    for _, body in sections.get("Покроковий дизайн уроку", []):
        numbered.extend(_evidence(x) for x in body if re.match(r"^\s*(?:\d{1,2}[.)]|етап\s+\d+|завдання\s+\d+(?:\s*\([^)]*\))?[.:]?)\s+\S", x.text, re.I) and _words(x.text)>=4)
    if len(seen)>=2 or len({x["fragment"] for x in numbered})>=2:
        result["Покроковий дизайн уроку"] = _yes("Розпізнано щонайменше два окремі етапи або нумеровані дії з текстом; послідовність наявна, педагогічну якість не оцінено.", stages or numbered)
    elif result["Покроковий дизайн уроку"]["status"].startswith("Так"):
        result["Покроковий дизайн уроку"] = _partial("Є опис ходу уроку, але окремі послідовні етапи не підтверджено.", result["Покроковий дизайн уроку"]["evidence"])

    # A resources heading alone or a random URL is not a confirmed source list.
    source_evidence = []
    for head, body in sections.get("Рекомендовані джерела та ресурси", []):
        references = [x for x in body if URL_RE.search(x.text) or (re.search(r"\b(?:19|20)\d{2}\b", x.text) and _words(x.text)>=4) or re.search(r"\b(?:ISBN|DOI)\b", x.text, re.I)]
        if references:
            source_evidence.extend([_evidence(head), *[_evidence(x) for x in references]])
    if source_evidence:
        result["Рекомендовані джерела та ресурси"] = _yes("У розділі джерел розпізнано URL, бібліографічний рік або ISBN/DOI. Ліцензію й достовірність не перевірено.", source_evidence)
    elif result["Рекомендовані джерела та ресурси"]["status"].startswith("Так") or out.links or _find(b, URL_RE):
        result["Рекомендовані джерела та ресурси"] = _partial("Знайдено текст розділу або гіперпосилання; бібліографічну повноту й належність ресурсу не підтверджено.", result["Рекомендовані джерела та ресурси"]["evidence"] + _find(b, URL_RE))

    # Alternative explicit evidence without a named heading is useful, but not proof of full compliance.
    for key, pattern in [
        ("Методичні акценти", ACTION_RE), ("Методичне забезпечення роботи вчителя", ACTION_RE),
        ("Система оцінювання", ASSESS_RE), ("Диференціація", DIFF_RE), ("Рефлексія", REFLECT_RE),
    ]:
        if result[key]["status"] == "Не підтверджено":
            candidates = _find(b, pattern, min_words=4)
            if candidates:
                result[key] = _partial("Знайдено явні мовні ознаки в тексті; повноту відповідного елемента не встановлено.", candidates)
    return result


def _worksheet(out, sections):
    b = out.blocks
    result = {}
    task_hits = {name: _find(b, pattern, limit=2, min_words=3) for name, pattern in TASK_TYPES.items()}
    task_hits = {name: hits for name, hits in task_hits.items() if hits}
    # One instruction can contain two action verbs; require two distinct fragments.
    distinct = {(e["location"], e["fragment"]) for hits in task_hits.values() for e in hits}
    task_evidence = [e for hits in task_hits.values() for e in hits]
    if len(task_hits)>=2 and len(distinct)>=2:
        result["Типи завдань"] = _yes("Розпізнано різні типи інструкцій: " + ", ".join(task_hits) + ".", task_evidence)
    elif task_hits:
        result["Типи завдань"] = _partial("Розпізнано окремі інструкції, але різноманіття типів не встановлено.", task_evidence)
    else:
        result["Типи завдань"] = _unknown("Типи завдань за явними інструкціями не розпізнано.")

    level_hits = {name: _find(b, pattern, limit=2) for name, pattern in LEVELS.items()}
    level_hits = {name: hits for name, hits in level_hits.items() if hits}
    # Explicit level labels are not proof tasks actually differ in cognitive difficulty.
    level_evidence = [e for hits in level_hits.values() for e in hits]
    if len(level_hits)>=2:
        result["Рівні складності"] = _partial("Позначено кілька рівнів: " + ", ".join(level_hits) + "; фактичну різницю складності не доведено.", level_evidence)
    elif level_hits or sections.get("Рівні складності"):
        result["Рівні складності"] = _partial("Є окрема ознака рівня складності; кілька рівнів не підтверджено.", level_evidence)
    else:
        result["Рівні складності"] = _unknown("Явні позначки рівнів складності не розпізнано.")

    answer_hits = _find(b, ANSWER_RE)
    if answer_hits:
        result["Поля відповідей"] = _yes("Знайдено явні маркери місця для внесення відповіді; розмір і зручність полів не оцінено.", answer_hits)
    elif out.blank_cells and _find(b, r"\bзаповн\w+\s+таблиц\w*"):
        result["Поля відповідей"] = _partial(f"Є вказівка заповнити таблицю; порожніх комірок у документі — {out.blank_cells}. Їх точне призначення не встановлено.", _find(b, r"\bзаповн\w+\s+таблиц\w*"))
    else:
        result["Поля відповідей"] = _unknown("Текстові маркери полів відповіді не знайдено; графічні лінії, порожні рамки й верстка можуть не розпізнаватися.")

    result["Рефлексія"] = _section_result(sections, "Рефлексія", words=3, signal=QUESTION_RE)
    if result["Рефлексія"]["status"] == "Не підтверджено" and (hits := _find(b, REFLECT_RE)):
        result["Рефлексія"] = _yes("Розпізнано явні рефлексійні запитання; змістову доцільність не оцінено.", hits)

    result["Глосарій"] = _unknown("Явний глосарій із поясненнями не розпізнано.")
    for heading, body in sections.get("Глосарій", []):
        definitions = [x for x in body if DEFINITION_RE.search(_normal(x.text)) and _words(x.text)>=4]
        if definitions:
            result["Глосарій"] = _yes("Розпізнано розділ глосарія та запис у формі «термін — пояснення»; правильність визначення не оцінено.", [_evidence(heading), *[_evidence(x) for x in definitions]])
            break
        result["Глосарій"] = _partial("Заголовок глосарія є, але записи термінів з поясненнями не підтверджено.", [_evidence(heading)])
    result["Призначення"] = _section_result(sections, "Призначення", words=4)
    if result["Призначення"]["status"] == "Не підтверджено" and (hits := _find(b, SELF_RE, min_words=4)):
        result["Призначення"] = _yes("Є явна інструкція щодо самостійної роботи; самодостатність матеріалу не оцінено.", hits)
    return result


def _presentation(out, sections):
    visual = out.images + out.diagrams
    image_status = _partial(f"Виявлено {out.images} растрових графічних об’єктів і {out.diagrams} структурних діаграм/SmartArt; зв’язок із ключовими моментами уроку та відображення не оцінено.") if visual else _unknown("Растрові об’єкти/структурні діаграми не знайдено; векторні фігури, формули або графіка PDF можуть бути наявні.")
    actions = _find(out.blocks, QUESTION_RE, min_words=3)
    goal = _section_result(sections, "Мета", words=4)
    if actions or goal["evidence"]:
        support = _partial(f"Виявлено навчальні інструкції або ознаки цілей у матеріалі ({out.units} слайдів/сторінок). Придатність для заняття чи відеоуроку не встановлено.", goal["evidence"] + actions)
    else:
        support = _unknown("Придатність презентації для заняття чи відеоуроку потребує змістової оцінки.")
    return {"Візуалізація ключових моментів": image_status, "Підтримка заняття / відеоуроку": support}


def _diagnostics(out, fmt):
    details = []
    urls = list(out.links)
    for block in out.blocks:
        urls += [(block.location, m.group().rstrip(".,;:!?)]}»")) for m in URL_RE.finditer(block.text)]
    seen = {}
    for loc, target in urls:
        target = str(target).strip()
        if target not in seen:
            seen[target] = loc
    valid = 0
    for target, loc in seen.items():
        try:
            uri = urlsplit("https://" + target if target.lower().startswith("www.") else target)
            ok = uri.scheme.lower() in ("http", "https") and bool(uri.hostname) and not any(c.isspace() for c in target)
            if ok:
                # Port validation does not perform DNS or make a network request.
                _ = uri.port
        except (ValueError, UnicodeError):
            ok = False
        if ok:
            valid += 1
            host = uri.hostname.casefold().rstrip(".")
            if host.endswith((".ru", ".рф", ".xn--p1ai")) or host in ("vk.com", "ok.ru", "yandex.ru", "mail.ru", "rutube.ru"):
                details.append({"criterion":"Походження вебресурсу", **_partial(f"Домен {host}: лише індикатор для додаткової перевірки, не доказ походження автора.", [{"location":loc,"fragment":target[:350]}])})
        else:
            details.append({"criterion":"Адреса ресурсу", **_partial("Зовнішня адреса не є звичайною синтаксично коректною HTTP(S)-адресою; можлива інша схема, пошта або пошкодження.", [{"location":loc,"fragment":target[:350]}])})
    details.insert(0, {"criterion":"Гіперпосилання (локально)", **_res(
        "Частково" if seen else "Не підтверджено",
        f"Знайдено {len(seen)} унікальних зовнішніх адрес, із них {valid} HTTP(S) із розпізнаним синтаксисом. Доступність, вміст, ліцензія й безпечність сайтів не перевірялися; мережевих запитів не було.")})
    details.append({"criterion":"QR-коди", **_res("Не перевірено","Декодування QR та перевірка цільового ресурсу в цій локальній версії не виконуються.")})
    if out.textless_units:
        details.append({"criterion":"Повнота доступного тексту", **_partial(
            f"{len(out.textless_units)}/{out.units} сторінок або слайдів без вилученого тексту: {', '.join(map(str,out.textless_units[:60]))}. Не вважаємо їх порожніми; OCR за наявності виконується окремо для мовного висновку.")})
    details.extend({"criterion":"Межі локальної перевірки", **_res("Не перевірено повністю", note)} for note in out.limitations)
    details.append({"criterion":"Змістова експертиза", **_res("Не перевірено","Фактологія, методична якість, вікова відповідність, антидискримінаційні аспекти, карти та ілюстрації за змістом цим модулем не оцінюються.")})
    return details



def word_font_measure(raw):
    """Measure main prose outside tables, by characters, with explicit inheritance."""
    from docx import Document
    from docx.oxml.ns import qn
    doc = Document(BytesIO(raw))
    def style_size(style):
        seen = set()
        while style is not None and style.style_id not in seen:
            seen.add(style.style_id)
            if style.font.size is not None:
                return float(style.font.size.pt)
            style = style.base_style
        return None
    default = None
    try:
        defaults = doc.styles.element.find(qn("w:docDefaults"))
        rdef = defaults.find(qn("w:rPrDefault")) if defaults is not None else None
        rpr = rdef.find(qn("w:rPr")) if rdef is not None else None
        sz = rpr.find(qn("w:sz")) if rpr is not None else None
        if sz is not None and sz.get(qn("w:val")) is not None:
            default = float(sz.get(qn("w:val"))) / 2
    except (AttributeError,TypeError,ValueError):
        default = None
    total = matching = unknown = 0
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            n = sum(ch.isalnum() for ch in run.text)
            if not n:
                continue
            total += n
            pt = float(run.font.size.pt) if run.font.size is not None else None
            for style in (run.style,paragraph.style):
                if pt is None:
                    pt = style_size(style)
            if pt is None:
                pt = default
            if pt is None:
                unknown += n
            elif abs(pt - 14) <= 0.1:
                matching += n
    return {"total":total,"matching":matching,"unknown":unknown,
            "percentage":100 * matching/total if total else None}

def font_display(font, fallback="Не перевірено"):
    """Use the established legacy ТОТ/provided-report majority convention; exact
    compliance with the literal font requirement is separately documented."""
    if not isinstance(font,dict) or not font.get("total"):
        return fallback
    total, matching = font["total"],font["matching"]
    unknown = font["unknown"]
    percentage = font["percentage"]
    if matching/total >= .5:
        return f"Так ({percentage:.1f}% тексту — 14 пт)"
    if (matching+unknown)/total < .5:
        return f"Ні ({percentage:.1f}% тексту — 14 пт)"
    return f"Частково ({percentage:.1f}% тексту — 14 пт)"

def _language_extra(raw, ext, original):
    """Supplemental text is not used as evidence of lesson structure."""
    from hashlib import sha256
    extra, coverage = [], []
    successes = failures = skipped = 0
    engine = ocr_available()
    image_cache = {}
    def read_image(data, location):
        nonlocal successes, failures, skipped
        if not engine:
            skipped += 1
            return
        try:
            # Decode image first; do not feed vectors, enormous images, or unbounded decompression to OCR.
            from PIL import Image
            with Image.open(BytesIO(data)) as img:
                if img.width * img.height > 25_000_000 or len(data)>32*1024*1024:
                    skipped += 1
                    return
                if img.width < 70 or img.height < 35:
                    skipped += 1
                    return
                digest=sha256(data).hexdigest()
                if digest not in image_cache:
                    img.thumbnail((2200,2200))
                    buf=BytesIO()
                    img.convert("RGB").save(buf,format="PNG")
                    image_cache[digest]=ocr_image(buf.getvalue())
                text=image_cache[digest]
            successes+=1
            if text.strip():
                extra.append((location+" (OCR)",text))
        except Exception:
            failures += 1

    if ext in (".docx",".pptx"):
        with ZipFile(BytesIO(raw)) as z:
            for info in z.infolist():
                name=info.filename
                is_word_extra=ext==".docx" and re.fullmatch(r"word/(?:header\d+|footer\d+|footnotes|endnotes)\.xml",name)
                is_ppt_extra=ext==".pptx" and re.fullmatch(r"ppt/(?:notesSlides/notesSlide\d+|charts/chart\d+|diagrams/data\d+)\.xml",name)
                if is_word_extra or is_ppt_extra:
                    try:
                        tree=_root(z,name)
                        namespace=W if is_word_extra else A
                        for j,p in enumerate(tree.iter(_q(namespace,"p")),1):
                            t=_paragraph_text(p,namespace)
                            if t.strip():extra.append((f"{name}, абзац {j}",t))
                        # Text in cached chart values can be separate from a:p.
                        if "/charts/" in name:
                            for j,v in enumerate(tree.iter(_q(C,"v")),1):
                                if (v.text or "").strip():extra.append((f"{name}, значення {j}",v.text))
                    except Exception as exc:
                        coverage.append(f"Не отримано текст {name}: {type(exc).__name__}.")
                if name.startswith(("word/media/","ppt/media/")) and not info.is_dir():
                    if info.file_size>32*1024*1024:
                        skipped+=1;continue
                    if PurePosixPath(name).suffix.lower() not in (".png",".jpg",".jpeg",".bmp",".tif",".tiff",".gif",".webp"):
                        skipped+=1;continue
                    if not engine:
                        skipped+=1;continue
                    read_image(z.read(info),name)
        if ext==".docx":coverage.append("Колонтитули та доступні виноски додатково опрацьовано; коментарі, вилучений текст і приховані об'єкти не включено до мовного висновку.")
        else:coverage.append("Доступні нотатки, текст діаграм і SmartArt додатково опрацьовано; текст майстер-слайдів та векторні об'єкти можуть потребувати окремої перевірки. OCR зображень PPTX прив'язано до ресурсу ZIP, а не до номера слайда.")
    elif ext==".pdf":
        import pymupdf
        with pymupdf.open(stream=raw,filetype="pdf") as doc:
            for number,page in enumerate(doc,1):
                # Scanned page: OCR complete page instead of every overlapping image.
                if number in original.textless_units:
                    if engine:
                        try:
                            scale=min(2.0,2200/max(page.rect.width,page.rect.height,1))
                            pix=page.get_pixmap(matrix=pymupdf.Matrix(scale,scale),alpha=False)
                            read_image(pix.tobytes("png"),f"Сторінка PDF {number}")
                        except Exception:
                            failures+=1
                    else:skipped+=1
                    continue
                for image in page.get_images(full=True):
                    xref=image[0]
                    if not engine:
                        skipped+=1;continue
                    try:
                        embedded=doc.extract_image(xref)
                        read_image(embedded["image"],f"Сторінка PDF {number}, зображення {xref}")
                    except Exception:
                        failures+=1
        coverage.append("OCR PDF: сторінки без текстового шару та доступні растрові зображення. Текст у векторних кривих і поза областями цих зображень може не розпізнаватися.")
    coverage.append(f"OCR: {'підключено' if engine else 'не підключено'}; опрацьовано {successes}, пропущено {skipped} (зокрема непідтримувані/дрібні), помилок {failures}. Результати OCR потребують звірення з оригіналом.")
    return extra,coverage


def _language_diagnostics(result):
    backend=result["backends"]
    findings=result["findings"]
    summary={"criterion":"Мовна перевірка (локально)", **_res("Частково",
        f"Стандарт: {result['standard']}. Перевірено {result['blocks_checked']} блоків, {result['characters_checked']} символів. "
        f"Правила: {backend['rules']}; словник: {backend['dictionary']}; граматика: {backend['grammar']}. "
        f"Зауважень: {len(findings)}. {result['limitation']} "
        +" ".join(result['extra_coverage']))}
    diagnostics=[summary]
    for finding in findings:
        reference=(f" Норма: {finding['standard_section']}. {finding['source']}." if finding.get("standard_section") else "")
        # Preserve all findings, including precise short fragment and local context.
        explanation=f"{finding['status']}. {finding['explanation']} Пропозиція: {finding['suggestion']}.{reference} Контекст: {finding['context']}"
        diagnostics.append({"criterion":f"Мовна перевірка — {finding['category']} [{finding['rule_id']}]", **_res(
            "Частково",explanation,[{"location":finding["location"],"fragment":finding["fragment"]}])})
    return diagnostics


def review_local(filename: str, raw: bytes, component: str) -> dict:
    component = {"teacher":"teacher_guide"}.get(component, component)
    ext = PurePosixPath(str(filename).replace("\\", "/")).suffix.lower()
    if ext == ".docx":
        out = _docx(raw)
    elif ext == ".pptx":
        out = _pptx(raw)
    elif ext == ".pdf":
        out = _pdf(raw)
    else:
        raise ValueError(f"Локальна структурна перевірка не підтримує {ext}.")
    sections = _sections(out.blocks)
    if component == "teacher_guide":
        criteria = _teacher(out, sections)
    elif component == "worksheet":
        criteria = _worksheet(out, sections)
    elif component == "presentation":
        criteria = _presentation(out, sections)
    else:
        criteria = {}
    if not out.blocks:
        # Graphic presence remains measured but textual criteria cannot be evaluated.
        for key in criteria:
            if key != "Візуалізація ключових моментів":
                criteria[key] = _res("Не перевірено", "Не отримано текстового шару; OCR не виконано.")
    diagnostics = _diagnostics(out, ext)
    language = None
    try:
        extra,coverage = _language_extra(raw,ext,out)
        language = review_language([(b.location,b.text) for b in out.blocks]+extra,extra_coverage=coverage)
        diagnostics.extend(_language_diagnostics(language))
    except Exception as exc:
        diagnostics.append({"criterion":"Мовна перевірка (локально)", **_res(
            "Не перевірено", f"Модуль не завершено: {type(exc).__name__}.")})
    font = None
    if ext == ".docx" and component in ("teacher_guide","worksheet"):
        try:
            font = word_font_measure(raw)
            diagnostics.append({"criterion":"Шрифт 14 пт (підрахунок частки)", **_res(
                font_display(font),
                f"Обраховано {font['total']} літер і цифр основного тексту поза таблицями, "
                f"не визначено явно {font['unknown']}. Показник переважного шрифту — за наявною методикою звіту (50%); "
                "це не замінює буквальної перевірки вимог ТЗ.")})
        except Exception as exc:
            diagnostics.append({"criterion":"Шрифт 14 пт (підрахунок частки)", **_res(
                "Не перевірено",f"Не вдалося визначити частку шрифту: {type(exc).__name__}: {exc}")})
    return {"version": LOCAL_REVIEW_VERSION, "criteria": criteria, "font": font,
            "diagnostics": diagnostics, "text_blocks": len(out.blocks), "language_review": language}


def explain_result(result):
    points = [f"{x.get('location','')}: «{x.get('fragment','')}»" for x in result.get("evidence", [])]
    return str(result.get("explanation","")) + (" Докази: " + " | ".join(points) if points else "")


def report_notes(local, lesson, component, filename):
    if not isinstance(local, dict):
        return []
    notes = []
    for name, record in list((local.get("criteria") or {}).items()) + [(item["criterion"],item) for item in local.get("diagnostics", [])]:
        notes.append({"lesson":lesson,"component":component,"file":filename,"criterion":name,
                      "status":record.get("status","Не перевірено"),"explanation":explain_result(record)})
    return notes


def aggregate_local(results):
    """Combine file versions conservatively; no unexamined duplicate gets a green status."""
    values = [str((r or {}).get("status", "Не перевірено")) for r in results]
    if not values:
        return "Не перевірено"
    if all(v.startswith("Так") for v in values):
        return "Так (наявність підтверджено)"
    if any(v.startswith(("Так", "Частково")) for v in values):
        return "Частково"
    if any(v.startswith("Не перевірено") for v in values):
        return "Не перевірено"
    return "Не підтверджено"
