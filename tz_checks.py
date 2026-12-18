"""Deterministic technical checks. No AI calls; preserve literal TЗ rules."""
from __future__ import annotations
from io import BytesIO
from pathlib import Path
from typing import Any
from zipfile import ZipFile
from xml.etree import ElementTree as ET
import shutil
import subprocess
import tempfile
import pymupdf

WORKSHEET_RULES = (("Додаток 1, п. 3.2", "мінімально 1–2 сторінки на урок", 1, 2), ("Додаток 1, п. 9.2", "мінімально 3–4 сторінки", 3, 4))
PRESENTATION_RULES = tuple((f"Додаток 1, п. {p}", "мінімально 10–15 слайдів" + (" на урок" if p == "3.2" else ""), 10, 15) for p in ("3.2", "4.3", "9.2"))
P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
REL = '{http://schemas.openxmlformats.org/package/2006/relationships}'
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

def _count_pptx_slides(data):
    with ZipFile(BytesIO(data)) as z:
        root = ET.fromstring(z.read('ppt/presentation.xml'))
        rel = ET.fromstring(z.read('ppt/_rels/presentation.xml.rels'))
        ids = {x.get('Id') for x in rel.findall(REL+'Relationship') if x.get('Type','').endswith('/slide')}
        slides = root.findall('.//'+P+'sldIdLst/'+P+'sldId')
        if any(x.get(R+'id') not in ids for x in slides):
            raise ValueError('Пошкоджені зв’язки слайдів')
        return len(slides)

def _render_docx(data):
    exe = shutil.which('libreoffice') or shutil.which('soffice')
    if not exe:
        return None, 'LibreOffice не встановлено'
    try:
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp); src = p/'document.docx'; src.write_bytes(data)
            result = subprocess.run([exe, '-env:UserInstallation='+ (p/'profile').as_uri(), '--headless', '--convert-to','pdf','--outdir',str(p),str(src)], capture_output=True, timeout=120)
            out = p/'document.pdf'
            if result.returncode or not out.is_file():
                return None, 'Не вдалося перетворити DOCX у PDF'
            with pymupdf.open(out) as doc:
                return len(doc), 'Рендеринг LibreOffice; залежить від доступних шрифтів'
    except (OSError, subprocess.TimeoutExpired, RuntimeError, ValueError):
        return None, 'Помилка або перевищення часу рендерингу DOCX'

def count_extent(filename: str, data: bytes, *, pdf_page_count: int | None = None) -> dict[str, Any]:
    ext = Path(filename).suffix.lower()
    if not isinstance(data, bytes): raise TypeError('data має містити байти файлу')
    if ext == '.pdf':
        with pymupdf.open(stream=data,filetype='pdf') as doc: count = len(doc)
        unit, method = 'сторінки', 'кількість сторінок у PDF'
    elif ext == '.pptx':
        count, unit, method = _count_pptx_slides(data), 'слайди', 'структура презентації PPTX'
    elif ext == '.docx':
        unit = 'сторінки'
        if pdf_page_count is not None:
            if type(pdf_page_count) is not int or pdf_page_count < 1: raise ValueError('Некоректний pdf_page_count')
            count, method = pdf_page_count, 'відповідна перевірена PDF-версія'
        else: count, method = _render_docx(data)
    else: raise ValueError(f'Непідтримуваний формат: {ext}')
    return dict(format=ext[1:].upper(),unit=unit,count=count,method=method,verified=count is not None)

def _evaluate_rule(count, clause, requirement, lower, upper):
    if count is None: status, explanation = 'не перевірено', 'Фактичний обсяг не визначено.'
    elif count < lower: status, explanation = 'грубе порушення', f'Обсяг {count} менший за {lower}.'
    elif count < upper: status, explanation = 'потребує уточнення формулювання ТЗ', f'Обсяг {count} між {lower} і {upper}; слово «мінімально» робить вимогу неоднозначною.'
    else: status, explanation = 'відповідає вимозі щодо обсягу', f'Обсяг {count} не менший за {upper}.'
    return dict(clause=clause,requirement=requirement,count=count,status=status,explanation=explanation)

def _check(requirement, status, explanation, count=None):
    return dict(clause='Формальні вимоги ТЗ (номер пункту не встановлено)',requirement=requirement,status=status,explanation=explanation,count=count)

def _ratio(data, ext):
    if ext == 'PPTX':
        with ZipFile(BytesIO(data)) as z:
            size = ET.fromstring(z.read('ppt/presentation.xml')).find(P+'sldSz')
            return [int(size.get('cx'))/int(size.get('cy'))] if size is not None else []
    with pymupdf.open(stream=data,filetype='pdf') as doc:
        return [p.rect.width/p.rect.height for p in doc if p.rect.height]

def _font_check(data):
    # Resolve direct run and paragraph styles conservatively; do not guess inherited sizes.
    from docx import Document
    doc = Document(BytesIO(data)); sizes=[]; unknown=0
    def paragraphs(parent):
        yield from parent.paragraphs
        for table in parent.tables:
            for row in table.rows:
                for cell in row.cells: yield from paragraphs(cell)
    for p in paragraphs(doc):
        for run in p.runs:
            if not run.text.strip(): continue
            size=run.font.size
            for style in (run.style,p.style):
                seen=set()
                while size is None and style is not None and style.style_id not in seen:
                    seen.add(style.style_id); size=style.font.size; style=style.base_style
            if size is None: unknown+=1
            else: sizes.append(size.pt)
    bad=sorted(set(s for s in sizes if abs(s-14)>0.01))
    status='не відповідає' if bad else 'не перевірено повністю'
    return _check('Розмір шрифту 14 пт',status,f'Виявлені розміри: {sorted(set(sizes))}; невизначені фрагменти: {unknown}. Перевірено основний текст і таблиці; колонтитули, текстові поля та складне успадкування не охоплено.')

def check_file_volume(filename: str,data: bytes,component: str,*,pdf_page_count: int|None=None):
    if component not in ('worksheet','presentation','teacher_guide'): raise ValueError('Невідомий компонент')
    extent=count_extent(filename,data,pdf_page_count=pdf_page_count); fmt=extent['format']; checks=[]
    allowed=('PDF','PPTX') if component=='presentation' else ('DOCX',)
    checks.append(_check('Формат файлу', 'відповідає' if fmt in allowed else 'потребує уточнення', f'Фактичний формат: {fmt}; очікуваний основний формат: {", ".join(allowed)}. PDF-копія може бути додатковою.'))
    note='Кожне формулювання ТЗ перевірено окремо.'
    if component=='presentation':
        if fmt=='PPTX': checks.extend(_evaluate_rule(extent['count'],*r) for r in PRESENTATION_RULES)
        elif fmt=='PDF': note='Кількість сторінок PDF не прирівняно до слайдів без підтвердження.'
        if fmt in ('PPTX','PDF'):
            ratios=_ratio(data,fmt); ok=bool(ratios) and all(abs(r-16/9)<0.01 for r in ratios)
            checks.append(_check('Пропорції 16:9','відповідає' if ok else ('не відповідає' if ratios else 'не перевірено'),f'Пропорції: {sorted(set(round(r,4) for r in ratios))}'))
    elif component=='worksheet' and extent['unit']=='сторінки': checks.extend(_evaluate_rule(extent['count'],*r) for r in WORKSHEET_RULES)
    elif component=='teacher_guide': note='Обсяг посібника оцінюється за чверть, а не за окремим уроком.'
    if component!='presentation' and fmt=='DOCX': checks.append(_font_check(data))
    return dict(filename=filename,component=component,extent=extent,checks=checks,note=note)

def check_presentation_pdf(filename,data,*,one_page_one_slide: bool):
    result=check_file_volume(filename,data,'presentation')
    if result['extent']['format']!='PDF': raise ValueError('Очікується PDF')
    if one_page_one_slide:
        result['checks'].extend(_evaluate_rule(result['extent']['count'],*r) for r in PRESENTATION_RULES)
        result['note']='Підтверджено: одна сторінка PDF відповідає одному слайду.'
    return result
