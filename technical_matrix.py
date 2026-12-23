"""Спільний Excel-звіт за перевіреним зразком від 11.12.2026.

Не викликає ШІ та не визначає відповідність самостійно: відображає
вже отримані результати перевірки. Кожен змістовий критерій лишається
непідтвердженим, якщо модуль аналізу не передав окремий результат.
"""
from io import BytesIO
import math
import re

BASE = ['Предмет', 'Клас', 'Урок', 'Файл']
TEACHER_CONTENT = ['Мета','Очікувані результати','Теоретичне ядро',
    'Покроковий дизайн уроку','Рекомендовані джерела та ресурси',
    'Методичні акценти','Система оцінювання','Диференціація','Рефлексія',
    'Додатки','Методичне забезпечення роботи вчителя']
WORKSHEET_CONTENT = ['Типи завдань','Рівні складності','Поля відповідей',
    'Рефлексія','Глосарій','Призначення']
PRESENTATION_CONTENT = ['Візуалізація ключових моментів','Підтримка заняття / відеоуроку']
TABLE_HEADERS = {
    'Конспект': BASE + ['Формат','Обсяг','Шрифт 14 пт'] + TEACHER_CONTENT + ['Тема уроку'],
    'Робочий аркуш': BASE + ['Формат','Обсяг','Шрифт 14 пт'] + WORKSHEET_CONTENT + ['Тема уроку'],
    'Презентація': BASE + ['Формат','Слайди (мін. 10)','16:9'] + PRESENTATION_CONTENT + ['Тема уроку'],
}
COLORS = {
    'yes':'B6D7A8', 'no':'F4CCCC', 'partial':'FFF2CC', 'unknown':'E7E6E6',
}

def status_color(value):
    """Статуси без оцінки ніколи не підфарбовуються зеленим."""
    s = str(value if value is not None else '').strip().casefold()
    if not s:
        return None
    # No result before positive keyword matching; e.g. «не відповідає».
    if s.startswith(('ні', 'не відповідає', 'грубе порушення', 'не знайдено')) or ' — ні' in s or re.search(r'\(−\d+\)',s):
        return COLORS['no']
    if s.startswith(('частково','потребує уточнення','не підтверджено','відхилень не підтверджено','не перевірено повністю')) or ' — частково' in s or s.endswith('*'):
        return COLORS['partial']
    if any(x in s for x in ('не оцінювалося','не перевірено','не встановлено','див. експертний','лише облік','не застосовується','слайди не підтверджено')) or s.startswith('?') or s=='—':
        return COLORS['unknown']
    if s=='так' or s.startswith(('так (','відповідає','наявний','повний')) or s.endswith(' — так') or '✓' in s:
        return COLORS['yes']
    if s.endswith(' — ні'):
        return COLORS['no']
    if s.endswith(' — частково'):
        return COLORS['partial']
    return None

def _safe_row(ws, values):
    ws.append(values)
    # Текст із завантажених документів не перетворюється на формули Excel.
    for cell in ws[ws.max_row]:
        if isinstance(cell.value, str):
            cell.data_type = 's'

def _row_sort(row):
    number = row.get('Урок')
    try:
        return (0, int(number), str(row.get('Файл','')))
    except (TypeError, ValueError):
        return (1,0,str(row.get('Файл','')))

def matrix_workbook(tables, notes=(), inventory=(), *, subject='', grade=None, mode_note=''):
    """Створює рівно 4 вкладки: три матриці ТЗ і примітки з інвентарем."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    wb=Workbook()
    wb.remove(wb.active)
    for name, headers in TABLE_HEADERS.items():
        ws=wb.create_sheet(name)
        _safe_row(ws,headers)
        for row in sorted(tables.get(name, []), key=_row_sort):
            values=[]
            for header in headers:
                value=row.get(header)
                if value is None:
                    value='Не перевірено' if header not in BASE+['Тема уроку'] else ''
                values.append(value)
            _safe_row(ws,values)
        ws.freeze_panes='E2'
        widths={'Предмет':34,'Клас':12,'Урок':10,'Файл':42,'Формат':16,
                'Обсяг':24,'Шрифт 14 пт':26,'Слайди (мін. 10)':24,'16:9':17,
                'Тема уроку':50,'Рекомендовані джерела та ресурси':28,
                'Методичне забезпечення роботи вчителя':29,'Покроковий дизайн уроку':24}
        for i,h in enumerate(headers,1):
            ws.column_dimensions[get_column_letter(i)].width=widths.get(h,21)
        ws.auto_filter.ref=ws.dimensions
    ws=wb.create_sheet('Примітки')
    note_headers=['Предмет','Клас','Урок','Компонент','Файл','Вимога / розділ','Результат','Пояснення']
    _safe_row(ws,note_headers)
    _safe_row(ws,[subject,grade,None,None,None,'Режим перевірки',None,mode_note or 'Результати передано модулем експертизи.'])
    _safe_row(ws,[subject,grade,None,None,None,'Позначення',None,
        'Так — підтверджено; Ні — встановлено невідповідність; Частково — підтвердження неповне; '
        'Не перевірено — недостатньо даних або критерій у цьому режимі не оцінювався.'])
    for note in notes:
        if isinstance(note,dict):
            _safe_row(ws,[note.get('subject',subject),note.get('grade',grade),
              note.get('lesson'),note.get('component'),note.get('file'),
              note.get('criterion','Примітка'),note.get('status'),note.get('explanation')])
        else:
            _safe_row(ws,[subject,grade,None,None,None,'Примітка',None,str(note)])
    if inventory:
        _safe_row(ws,[subject,grade,None,None,None,'Інвентар матеріалів',None,
            'Перелік усіх виявлених файлів; облік не є підтвердженням відповідності ТЗ.'])
        for item in inventory:
            if isinstance(item,dict):
                explanation='; '.join(str(v) for v in (
                    item.get('format'),item.get('volume'),item.get('unit'),item.get('note'),item.get('path')) if v is not None)
                _safe_row(ws,[subject,grade,item.get('lesson'),item.get('component'),
                             item.get('file'),'Інвентар',None,explanation])
            else:
                # Legacy ТОТ inventory: lesson, name, type, format, volume, unit, note.
                row=list(item)+[None]*7
                explanation='; '.join(str(v) for v in row[3:7] if v is not None)
                _safe_row(ws,[subject,grade,row[0],row[2],row[1],'Інвентар',None,explanation])
    ws.freeze_panes='C2'
    ws.auto_filter.ref=ws.dimensions
    for i,width in enumerate([34,12,10,29,44,39,27,92],1):
        ws.column_dimensions[get_column_letter(i)].width=width

    for sheet in wb:
        sheet.sheet_view.showGridLines=True
        for cell in sheet[1]:
            cell.fill=PatternFill('solid',fgColor='D9E5F1')
            cell.font=Font(name='Calibri',size=11,bold=True,color='19344B')
            cell.alignment=Alignment(wrap_text=True,vertical='center')
        sheet.row_dimensions[1].height=32
        for cells in sheet.iter_rows(min_row=2):
            lines=1
            for cell in cells:
                cell.font=Font(name='Calibri',size=11,color='222222')
                cell.alignment=Alignment(wrap_text=True,vertical='center')
                # Do not apply semantic color to subject, lesson, filename or notes.
                if sheet.title=='Примітки':
                    eligible=cell.column==7
                else:
                    eligible=5 <= cell.column < sheet.max_column
                color=status_color(cell.value) if eligible else None
                if color:
                    cell.fill=PatternFill('solid',fgColor=color)
                width=sheet.column_dimensions[cell.column_letter].width
                text=str(cell.value if cell.value is not None else '')
                lines=max(lines,sum(max(1,math.ceil(len(x)/max(5,width-3))) for x in text.split('\n')))
            sheet.row_dimensions[cells[0].row].height=min(150,max(20,15*lines))
    out=BytesIO()
    wb.save(out)
    return out.getvalue()
