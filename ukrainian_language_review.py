"""Локальний мовний аналіз. Не викликає ШІ, не використовує зовнішні сервіси.
Повертає усі збіги; нормативне написання, словникові й редакторські сигнали розділено.
"""
from __future__ import annotations

from collections import defaultdict
from functools import lru_cache
from hashlib import sha256
from pathlib import Path
from typing import Iterable
import json
import os
import re
import shutil
import subprocess
import unicodedata
from urllib.parse import urlencode
from urllib.request import Request, build_opener, ProxyHandler, HTTPRedirectHandler

_BASE = Path(__file__).resolve().parent
RULES_PATH = _BASE / "pravopys_rules.json"
EXCEPTIONS_PATH = _BASE / "pravopys_exceptions.json"
_WORD = re.compile(r"(?<![\w])(?:[А-Яа-яІіЇїЄєҐґ]+(?:[’'ʼ-][А-Яа-яІіЇїЄєҐґ]+)*)(?![\w])")
_UK = re.compile(r"[А-Яа-яІіЇїЄєҐґ]")
_SKIP = re.compile(r"(?:https?://|www\.)[^\s<>]+|[\w.+-]+@[\w.-]+\.[A-Za-zА-Яа-яІіЇїЄєҐґ]+",re.I)
_QUOTE_CONTEXT = re.compile(r"\b(?:виправ(?:те|ити)?|помилк\w*|неправильно|правильне написання|обери правильн\w*|цитат\w*|випиш\w*|знайди\s+помилк\w*|знайдіть\s+помилк\w*)\b",re.I)
_UK_APOSTROPHES = str.maketrans({"’":"'","ʼ":"'","‘":"'"})
_CONTEXT_REGISTRY="_".join((os.getenv("UK_REVIEW_LT_PORT",""),os.getenv("UK_REVIEW_OCR","auto")))

def _read(path):
    return json.loads(path.read_text(encoding="utf-8"))

@lru_cache(maxsize=1)
def _data():
    meta=_read(RULES_PATH); exc=_read(EXCEPTIONS_PATH)
    ids=set(); compiled=[]
    for rule in meta["rules"]:
        if rule["id"] in ids:
            raise ValueError("Повторний ідентифікатор правила: "+rule["id"])
        ids.add(rule["id"])
        if rule["kind"]!="рекомендація" and not (rule["source"] and rule["section"]):
            raise ValueError("Відсутня нормативна підстава: "+rule["id"])
        compiled.append((rule,re.compile(rule["pattern"],re.IGNORECASE)))
    return meta,compiled,exc

@lru_cache(maxsize=1)
def _hunspell():
    exe=shutil.which("hunspell")
    if not exe:
        return None
    for stem in ("/usr/share/hunspell/uk_UA","/usr/share/myspell/dicts/uk_UA",
                 os.getenv("UK_REVIEW_HUNSPELL_DICT","")):
        if stem and Path(stem+".dic").is_file() and Path(stem+".aff").is_file():
            return (exe,stem)
    return None

@lru_cache(maxsize=1)
def ocr_available():
    if os.getenv("UK_REVIEW_OCR","auto").lower() in {"0","off","false"}:
        return False
    exe=shutil.which("tesseract")
    if not exe:return False
    try:
        proc=subprocess.run([exe,"--list-langs"],capture_output=True,text=True,timeout=5,check=True)
        return "ukr" in proc.stdout.splitlines()
    except (OSError,subprocess.SubprocessError):
        return False

def review_version():
    # Bump the parent cache only for local review; do not invalidate saved AI responses.
    materials=RULES_PATH.read_bytes()+EXCEPTIONS_PATH.read_bytes()+Path(__file__).read_bytes()
    options=f"{bool(_hunspell())}|{ocr_available()}|{_CONTEXT_REGISTRY}".encode()
    return "uk-language-v1-"+sha256(materials+options).hexdigest()[:14]

def _normalized(s):
    return unicodedata.normalize("NFC",str(s)).replace("\u00ad","")

def _spans(text):
    return [(m.start(),m.end()) for m in _SKIP.finditer(text)]

def _blocked(start,end,spans):
    return any(start<b and end>a for a,b in spans)

def _wordkey(text):
    return text.translate(_UK_APOSTROPHES).casefold()

def _finding(location,text,start,end,rule, *, ocr=False):
    frag=text[start:end]
    proposed=rule["replacement"]
    if rule["kind"]!="регістр" and frag.isupper():
        proposed=proposed.upper()
    elif rule["kind"]!="регістр" and frag[:1].isupper():
        proposed=proposed[:1].upper()+proposed[1:]
    context_uncertain=ocr or bool(_QUOTE_CONTEXT.search(text)) or any(mark in text for mark in ('«','»','“','”','"'))
    normative=rule["kind"]!="рекомендація"
    # Exact form disagreement is distinct from an assertion that the author made an error.
    status="Правописна невідповідність" if normative and not context_uncertain else "Потребує уточнення"
    if not normative:status="Рекомендація"
    return {"rule_id":rule["id"],"category":rule["category"],"status":status,
            "location":location,"fragment":frag,"context":text[max(0,start-55):min(len(text),end+55)],
            "suggestion":proposed,"standard_section":rule["section"],"source":rule["source"],
            "explanation":rule["explanation"]+(" Розпізнано в OCR; звірити з оригіналом." if ocr else "")+
                (" Можливий навчальний приклад або цитата; не кваліфікувати автоматично як авторську помилку." if context_uncertain and not ocr else "")}

def check_rules(text: str,location="Текст", *, ocr=False):
    text=_normalized(text); _,rules,exc=_data()
    spans=_spans(text); found=[]
    ignored={_wordkey(x) for x in exc.get("ignore_phrases",[])}
    for rule,rx in rules:
        for m in rx.finditer(text):
            if _blocked(*m.span(),spans) or _wordkey(m.group()) in ignored:continue
            if rule["kind"]=="регістр" and (" ".join(m.group().split())==rule["replacement"] or m.group().isupper()):
                continue
            found.append(_finding(location,text,*m.span(),rule,ocr=ocr))
    return found

def _spell_unknown(words):
    engine=_hunspell()
    if not engine:return None
    exe,dictionary=engine
    result=set()
    # Dictionary lookup in batches; no shell and no document text is sent outside the process.
    for start in range(0,len(words),1500):
        sample=words[start:start+1500]
        proc=subprocess.run([exe,"-d",dictionary,"-i","UTF-8","-l"],
                            input="\n".join(sample)+"\n",capture_output=True,text=True,
                            encoding="utf-8",timeout=30,check=True)
        if proc.stderr.strip() and "cannot open" in proc.stderr.lower():
            raise RuntimeError("Hunspell не зміг відкрити словник")
        result.update(_wordkey(x.strip()) for x in proc.stdout.splitlines() if x.strip())
    return result

class _NoRedirect(HTTPRedirectHandler):
    def redirect_request(self,*args,**kwargs):
        return None

def _lt_check(text):
    # Local server only, configured explicitly by administrator. No proxy or public API fallback.
    configured=os.getenv("UK_REVIEW_LT_PORT","").strip()
    if not configured:return None
    port=int(configured)
    if not 1<=port<=65535:raise ValueError("Некоректний порт LanguageTool.")
    opener=build_opener(ProxyHandler({}),_NoRedirect())
    req=Request(f"http://127.0.0.1:{port}/v2/check",
                data=urlencode({"language":"uk-UA","text":text,"level":"default"}).encode("utf-8"))
    with opener.open(req,timeout=20) as response:
        data=json.loads(response.read(4_000_001))
    if not isinstance(data.get("matches"),list):raise ValueError("Некоректна відповідь LanguageTool")
    return data["matches"]

def _utf16_to_py(text,units):
    """LanguageTool offsets refer to Java UTF-16 code units."""
    return len(text.encode("utf-16-le")[:2*units].decode("utf-16-le",errors="ignore"))

def _split_lt(text):
    # No length truncation: preserve all chunks. Prefer whitespace boundaries.
    while len(text)>3500:
        cut=text.rfind(" ",0,3500)
        if cut<100:cut=3500
        yield text[:cut]
        text=text[cut:]
    if text:yield text

def review_language(blocks: Iterable[tuple[str,str]], *, extra_coverage=None):
    meta,rules,exc=_data(); findings=[]; block_list=[]
    words=defaultdict(list)
    accepted={_wordkey(x) for x in exc["accepted_words"]}
    for loc,text in blocks:
        text=_normalized(text)
        if not text.strip():continue
        loc=str(loc); is_ocr="OCR" in loc
        block_list.append((loc,text))
        current=check_rules(text,loc,ocr=is_ocr)
        findings.extend(current)
        spans=_spans(text)
        # Avoid issuing dictionary duplicates for already identified form mismatches.
        for m in _WORD.finditer(text):
            word=m.group(); key=_wordkey(word)
            if len(word)<3 or word.isupper() or key in accepted or _blocked(*m.span(),spans):continue
            if any(f["fragment"].casefold()==word.casefold() for f in current):continue
            words[key].append((loc,text,m.start(),m.end()))
    backend={"rules":len(rules),"dictionary":"не підключено","grammar":"не підключено"}
    try:
        unknown=_spell_unknown(list(words))
        if unknown is not None:
            backend["dictionary"]=f"перевірено {len(words)} унікальних словоформ"
            for key in unknown:
                for loc,text,start,end in words.get(key,[]):
                    findings.append({"rule_id":"HUNSPELL_UK","category":"Словникова перевірка","status":"Потребує уточнення",
                     "location":loc,"fragment":text[start:end],"context":text[max(0,start-40):end+40],
                     "suggestion":"Звірити слово з нормативним словником; можливий спеціальний термін або власна назва.",
                     "standard_section":None,"source":None,"explanation":"Словоформа не розпізнана локальним словником Hunspell; це не доказ помилки."})
    except (OSError,subprocess.SubprocessError,RuntimeError) as exc:
        backend["dictionary"]="не завершено: "+type(exc).__name__
    if os.getenv("UK_REVIEW_LT_PORT","").strip():
        completed=0
        try:
            for loc,text in block_list:
                for chunk in _split_lt(text):
                    for m in _lt_check(chunk) or []:
                        start=_utf16_to_py(chunk,int(m.get("offset",0)))
                        end=_utf16_to_py(chunk,int(m.get("offset",0))+int(m.get("length",0)))
                        if _blocked(start,end,_spans(chunk)):continue
                        frag=chunk[start:end]
                        if not frag.strip():continue
                        rule=m.get("rule",{})
                        # suggestions not a normative citation; accepted known variants protected.
                        if _wordkey(frag) in accepted:continue
                        findings.append({"rule_id":"LT:"+str(rule.get("id","unknown")),"category":"Граматика / пунктуація (LanguageTool)",
                         "status":"Потребує уточнення","location":loc,"fragment":frag,"context":chunk[max(0,start-40):end+40],
                         "suggestion":" / ".join(x.get("value","") for x in m.get("replacements",[])[:3]),
                         "standard_section":None,"source":None,"explanation":str(m.get("message","Сигнал LanguageTool"))})
                completed+=1
            backend["grammar"]=f"перевірено {completed}/{len(block_list)} блоків"
        except (OSError,ValueError,TypeError) as exc:
            backend["grammar"]=f"частково: {completed}/{len(block_list)} блоків; {type(exc).__name__}"
    unique={}
    for f in findings:
        key=(f["location"],f["rule_id"],f["fragment"],f["context"],f["suggestion"])
        unique[key]=f
    return {"edition":meta["edition"],"standard":meta["authority"],"source":meta["source"],
            "blocks_checked":len(block_list),"characters_checked":sum(len(t) for _,t in block_list),
            "ukrainian_blocks":sum(bool(_UK.search(t)) for _,t in block_list),
            "backends":backend,"extra_coverage":list(extra_coverage or []),
            "findings":list(unique.values()),"limitation":"Не всі норми автоматизовано. Відсутність зауважень не доводить повну грамотність. Цитати, спеціальні вправи, формули й власні назви потребують контексту."}

def ocr_image(png: bytes):
    """Tesseract local, non-network. Returns text or raises; caller tracks coverage."""
    if not ocr_available():raise RuntimeError("Tesseract/ukr не підключено")
    p=subprocess.run([shutil.which("tesseract"),"stdin","stdout","-l","ukr","--psm","11"],
                     input=png,capture_output=True,timeout=35,check=True)
    return p.stdout.decode("utf-8",errors="replace").strip()
