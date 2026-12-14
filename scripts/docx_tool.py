#!/usr/bin/env python3
"""Local DOCX skeletons, opt-in style normalization and limited structural audit."""
import argparse
import json
import re
import sys
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt, RGBColor

FONT = 'Times New Roman'
MARGINS = {'left_margin':30,'right_margin':15,'top_margin':20,'bottom_margin':20}
RESUME = [
    'Наименование ВКР','Актуальность темы ВКР','Степень разработанности темы ВКР',
    'Цель ВКР','Задачи ВКР','Объект исследования','Предмет исследования',
    'Область исследования','Методология и методы исследования','Информационно-эмпирическая база',
    'Научная новизна исследования','Теоретическая и практическая значимость',
    'Степень достоверности результатов','Апробация и внедрение результатов',
    'Публикации','Расширенная структура работы','Ориентировочные результаты']
STRUCT = {'Введение','Заключение','Список использованных источников'}


def element(name, **attrs):
    el = OxmlElement(name)
    for k,v in attrs.items(): el.set(qn(k), str(v))
    return el


def style(doc, name):
    if name not in doc.styles:
        s = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        s.base_style = doc.styles['Normal']
        return s
    return doc.styles[name]


def set_font(s, size, bold=False):
    s.font.name = FONT
    s.font.size = Pt(size)
    s.font.bold = bold
    s.font.italic = False
    s.font.underline = False
    s.font.color.rgb = RGBColor(0,0,0)
    rf = s.element.get_or_add_rPr().rFonts
    for a in ('ascii','hAnsi','eastAsia','cs'):
        rf.set(qn('w:'+a), FONT)
    for a in ('asciiTheme','hAnsiTheme','eastAsiaTheme','cstheme'):
        rf.attrib.pop(qn('w:'+a),None)


def layout(s, size, indent, align, bold=False, before=0, after=0, page=False, keep=False):
    set_font(s,size,bold)
    f=s.paragraph_format
    f.alignment=align; f.first_line_indent=Cm(indent); f.left_indent=Mm(0); f.right_indent=Mm(0)
    f.line_spacing=1.5; f.space_before=Pt(before); f.space_after=Pt(after)
    f.page_break_before=page; f.keep_with_next=keep; f.widow_control=True
    f.keep_together=keep
    # Explicitly suppress automatic hyphenation for headings.
    if keep:
        pp=s.element.get_or_add_pPr()
        if pp.find(qn('w:suppressAutoHyphens')) is None: pp.append(element('w:suppressAutoHyphens'))


def configure_styles(doc, body):
    ind=1.25 if body==14 else 1.1
    J=WD_ALIGN_PARAGRAPH.JUSTIFY; C=WD_ALIGN_PARAGRAPH.CENTER; L=WD_ALIGN_PARAGRAPH.LEFT
    layout(style(doc,'Normal'),body,ind,J)
    layout(style(doc,'Heading 1'),body+2,ind,J,True,after=body*1.5,page=True,keep=True)
    for level in range(2,10):
        layout(style(doc,f'Heading {level}'),body,ind,J,True,before=body*1.5,after=body*1.5,keep=True)
    layout(style(doc,'MISIS Structural'),body+2,0,C,True,after=body*1.5,page=True,keep=True)
    # Only structural headings that belong in TOC have outline level 0.
    pp=doc.styles['MISIS Structural'].element.get_or_add_pPr()
    old=pp.find(qn('w:outlineLvl'))
    if old is not None: pp.remove(old)
    pp.append(element('w:outlineLvl', **{'w:val':0}))
    layout(style(doc,'MISIS Front'),body+2,0,C,True,after=body*1.5,page=True,keep=True)
    layout(style(doc,'MISIS Title'),body,0,C)
    layout(style(doc,'MISIS Table Caption'),body,0,L,before=body*1.5,keep=True)
    layout(style(doc,'MISIS Figure Caption'),body,0,C,keep=True)
    layout(style(doc,'MISIS Table Source'),body,0,L,after=body*1.5)
    layout(style(doc,'MISIS Figure Source'),body,0,C,after=body*1.5)
    layout(style(doc,'MISIS Table Unit'),body,0,WD_ALIGN_PARAGRAPH.RIGHT,keep=True)
    layout(style(doc,'MISIS Table Text'),max(10,body-2),0,L)
    layout(style(doc,'MISIS Table Number'),max(10,body-2),0,C)
    layout(style(doc,'MISIS Formula'),body,0,L,before=body*1.5,after=body*1.5)
    f=doc.styles['MISIS Formula'].paragraph_format
    f.tab_stops.clear_all(); f.tab_stops.add_tab_stop(Mm(82.5),WD_TAB_ALIGNMENT.CENTER); f.tab_stops.add_tab_stop(Mm(165),WD_TAB_ALIGNMENT.RIGHT)
    layout(style(doc,'Footer'),body,0,C)
    for i in range(1,10):
        s=style(doc,f'TOC {i}'); layout(s,body,0,L)
        f=s.paragraph_format; f.left_indent=Cm(0.5*(i-1)); f.tab_stops.clear_all()
        f.tab_stops.add_tab_stop(Mm(165),WD_TAB_ALIGNMENT.RIGHT,WD_TAB_LEADER.SPACES)


def page_setup(doc):
    sec=doc.sections[0]; sec.page_width=Mm(210); sec.page_height=Mm(297)
    for k,v in MARGINS.items(): setattr(sec,k,Mm(v))
    sec.footer_distance=Mm(10); sec.different_first_page_header_footer=True
    p=sec.footer.paragraphs[0]; p.style='Footer'; p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    field(p,'PAGE','2')


def field(p, instruction, placeholder=''):
    r=p.add_run(); r._r.append(element('w:fldChar',**{'w:fldCharType':'begin'}))
    r=p.add_run(); instr=element('w:instrText'); instr.set(qn('xml:space'),'preserve'); instr.text=' '+instruction+' '; r._r.append(instr)
    r=p.add_run(); r._r.append(element('w:fldChar',**{'w:fldCharType':'separate'}))
    p.add_run(placeholder)
    r=p.add_run(); r._r.append(element('w:fldChar',**{'w:fldCharType':'end'}))


def front(doc, text): return doc.add_paragraph(text,'MISIS Front')
def structural(doc,text): return doc.add_paragraph(text,'MISIS Structural')
def placeholder(doc,text): return doc.add_paragraph('⟦'+text+'⟧')


def make_new(kind,body):
    d=Document(); configure_styles(d,body); page_setup(d)
    d.core_properties.author=''; d.core_properties.last_modified_by=''; d.core_properties.title='Шаблон НИР / ВКР'; d.core_properties.comments=''
    for t in ['НИТУ МИСИС','ИНСТИТУТ ЭКОНОМИКИ И УПРАВЛЕНИЯ ПРОМЫШЛЕННЫМИ ПРЕДПРИЯТИЯМИ ИМ. ВЛАДИМИРА АНДРЕЕВИЧА РОМЕНЦА','КАФЕДРА ЭКОНОМИКИ','НАПРАВЛЕНИЕ ПОДГОТОВКИ ⟦указать⟧']:
        d.add_paragraph(t,'MISIS Title')
    p=d.add_paragraph('ВЫПУСКНАЯ КВАЛИФИКАЦИОННАЯ РАБОТА' if kind=='vkr' else 'ОТЧЕТ\nО НАУЧНО-ИССЛЕДОВАТЕЛЬСКОЙ РАБОТЕ МАГИСТРАНТА\nВ СЕМЕСТРЕ','MISIS Title'); p.paragraph_format.space_before=Pt(72)
    d.add_paragraph('⟦Ф.И.О. обучающегося⟧','MISIS Title')
    if kind=='vkr': d.add_paragraph('⟦Утвержденная тема и реквизиты по официальному титулу ВКР⟧','MISIS Title')
    else: d.add_paragraph(f'За {kind[-1]} семестр ⟦учебный год⟧','MISIS Title')
    p=d.add_paragraph('Научный руководитель: ⟦Ф.И.О., должность, степень, звание⟧','MISIS Title'); p.paragraph_format.space_before=Pt(36)
    p=d.add_paragraph('Москва ⟦год⟧','MISIS Title'); p.paragraph_format.space_before=Pt(72)
    if kind=='vkr':
        front(d,'Задание'); placeholder(d,'Заменить этот лист официальной формой задания и титул — утвержденной формой ВКР; не имитировать подписи.')
        front(d,'Аннотация'); placeholder(d,'Русская аннотация'); front(d,'Abstract'); placeholder(d,'Английская аннотация')
    front(d,'Содержание'); p=d.add_paragraph(); field(p,r'TOC \o "1-3" \t "MISIS Structural,1" \h \z','Обновите содержание в Word; проверьте отсутствие отточий.')
    d.settings.element.append(element('w:updateFields',**{'w:val':'true'}))
    structural(d,'Введение'); placeholder(d,'Актуальность, цель, задачи, объект, предмет и другие применимые элементы; для НИР — цели этапа.')
    if kind=='nir1':
        d.add_paragraph('1 Резюме научно-исследовательской работы','Heading 1')
        for i,title in enumerate(RESUME,1):
            p=d.add_paragraph(f'1.{i} {title}','Heading 2'); placeholder(d,'Заполнить на основе проверенных материалов')
            if i==8:
                p=d.add_paragraph('Промежуточный итог: укрупненная структура и детальный план первой главы','Heading 3'); placeholder(d,'Главы, пункты первой главы, содержание и ожидаемые результаты')
    else:
        chapters=[1,2,3] if kind=='vkr' else [int(kind[-1])-1]
        for ch in chapters:
            d.add_paragraph(f'{ch} ⟦Название главы⟧','Heading 1')
            for j in (1,2):
                d.add_paragraph(f'{ch}.{j} ⟦Название подраздела⟧','Heading 2'); placeholder(d,'Текст подраздела и краткий вывод')
            p=d.add_paragraph(f'Выводы по разделу {ch}','Heading 2'); placeholder(d,'Обобщенные выводы по главе')
    structural(d,'Заключение'); placeholder(d,'Фактические итоги и ограничения')
    structural(d,'Список использованных источников'); placeholder(d,'Проверенные библиографические записи в порядке первого упоминания')
    return d


def validate_docx(path):
    if path.suffix.lower() != '.docx': raise ValueError('Только .docx; старые .doc преобразуйте отдельно.')
    with ZipFile(path) as z:
        names=z.namelist()
        if any('vbaProject' in n or n.startswith('word/embeddings/') or n.startswith('_xmlsignatures/') for n in names):
            raise ValueError('Документ с макросами, вложенными объектами или цифровой подписью требует ручной обработки.')
        if sum(i.file_size for i in z.infolist())>200*1024*1024: raise ValueError('Размер распакованного документа превышает 200 МБ.')


def value_mm(v): return None if v is None else round(v.mm,2)
def inherited(p, attr):
    val=getattr(p.paragraph_format,attr)
    if val is not None: return val
    s=p.style; seen=set()
    while s is not None and s.style_id not in seen:
        seen.add(s.style_id); val=getattr(s.paragraph_format,attr)
        if val is not None: return val
        s=s.base_style
    return None


def font_value(run,p,attr):
    val=getattr(run.font,attr)
    if val is not None: return val
    for s in (run.style,p.style):
        seen=set()
        while s is not None and s.style_id not in seen:
            seen.add(s.style_id); val=getattr(s.font,attr)
            if val is not None: return val
            s=s.base_style
    return None


def audit(d,body):
    out=[]
    def issue(code,where,message,level='warning'):
        out.append(dict(code=code,where=where,message=message,level=level))
    for i,s in enumerate(d.sections,1):
        where=f'раздел Word {i}'
        dims=(value_mm(s.page_width),value_mm(s.page_height))
        if not any(all(a is not None and abs(a-b)<=0.1 for a,b in zip(dims,target)) for target in [(210,297),(297,210)]): issue('page-size',where,'Размер не A4; проверить допустимость приложения.')
        if all(x is not None for x in dims) and dims[0]>dims[1]: issue('landscape',where,'Проверить альбомную ориентацию и расположение номера страницы.')
        for k,v in MARGINS.items():
            actual=value_mm(getattr(s,k))
            if actual is None or abs(actual-v)>0.1: issue('margin',where,f'{k}: {actual} мм, ожидается {v} мм.', 'error')
        if i==1 and not s.different_first_page_header_footer: issue('title-page',where,'Не включен особый колонтитул первой страницы.')
        if i==1 and 'PAGE' not in s.footer._element.xml: issue('page-field',where,'Не найдено поле PAGE в основном нижнем колонтитуле.')
        if i==1 and re.search(r'\bPAGE\b',s.first_page_footer._element.xml): issue('title-number',where,'Поле PAGE есть на титульном листе.')
        if i>1 and s._sectPr.find(qn('w:pgNumType')) is not None and s._sectPr.find(qn('w:pgNumType')).get(qn('w:start')) is not None: issue('page-restart',where,'Нумерация страниц может начинаться заново.')
    for i,p in enumerate(d.paragraphs,1):
        t=p.text.strip(); name=p.style.name; loc=f'абзац {i}'
        if not t: continue
        if '⟦' in t: issue('placeholder',loc,'Незаполненное поле шаблона.','error')
        is_head=bool(re.fullmatch(r'Heading [1-9]',name)) or name in ('MISIS Structural','MISIS Front')
        if is_head and t.endswith('.'): issue('heading-dot',loc,'Заголовок заканчивается точкой.')
        if is_head and re.match(r'^\d+(?:\.\d+)*\.\s',t): issue('heading-number',loc,'Конечная точка после номера; проверить профиль НИР/ВКР.')
        if name not in ('Normal','Body Text') and not is_head: continue
        # Plain Normal text could be title, caption, bibliography or formula; only flag likely prose.
        prose=name=='Body Text' or (name=='Normal' and len(t)>=100 and not re.match(r'^(Таблица|Рисунок|Источник|Примечание|\d+[.)]\s|⟦)',t))
        if not (prose or is_head): continue
        expected=body+2 if name in ('Heading 1','MISIS Structural','MISIS Front') else body
        spacing=inherited(p,'line_spacing')
        if not isinstance(spacing,(float,int)) or abs(spacing-1.5)>0.01: issue('spacing',loc,'Не подтвержден полуторный межстрочный интервал.')
        if prose:
            indent=value_mm(inherited(p,'first_line_indent'))
            if indent is None or abs(indent-(12.5 if body==14 else 11))>0.1: issue('indent',loc,'Красная строка не соответствует профилю.')
            if inherited(p,'alignment')!=WD_ALIGN_PARAGRAPH.JUSTIFY: issue('alignment',loc,'Основной текст не выровнен по ширине.')
        if name in ('Heading 1','MISIS Structural') and not inherited(p,'page_break_before'): issue('heading-page',loc,'Не обнаружен разрыв перед главой; проверить фактическую страницу.')
        if is_head and name.startswith('Heading ') and name!='Heading 1' and inherited(p,'page_break_before'): issue('subheading-page',loc,'Подраздел начинает новую страницу.')
        for r in p.runs:
            if not r.text.strip(): continue
            f=font_value(r,p,'name'); sz=font_value(r,p,'size')
            if f!=FONT: issue('font',loc,f'Гарнитура {f or "не определена"}; ожидается {FONT}.'); break
            if sz is None or abs(sz.pt-expected)>0.1: issue('font-size',loc,f'Кегль {sz.pt if sz else "не определен"}; ожидается {expected}.'); break
    for i,t in enumerate(d.tables,1):
        if len(t.columns)==2: issue('two-column-table',f'таблица {i}','Две графы: проверить исключения и назначение таблицы (М, прил. 5).')
        if any(r.font.size and r.font.size.pt<10 for row in t.rows for c in row.cells for p in c.paragraphs for r in p.runs): issue('table-font',f'таблица {i}','Явный размер шрифта менее 10 пт.')
    # Bibliography and citations: intentionally heuristic and only for conventional numbering.
    idx=next((i for i,p in enumerate(d.paragraphs) if p.text.strip().lower() in ('список использованных источников','список использованной литературы','список литературы')),None)
    if idx is not None:
        entries=[]
        for p in d.paragraphs[idx+1:]:
            if p.text.strip().lower().startswith('приложение '): break
            m=re.match(r'^\s*(\d+)[.)]\s',p.text)
            if m: entries.append(int(m.group(1)))
        if entries:
            refs=[]
            for p in d.paragraphs[:idx]: refs.extend(int(n) for n in re.findall(r'\[(\d+)(?:,\s*с\.\s*\d+(?:[–-]\d+)?)?\]',p.text))
            for n in sorted(set(refs)-set(entries)): issue('citation-missing','библиография',f'Ссылка [{n}] без найденной записи.')
            for n in sorted(set(entries)-set(refs)): issue('citation-review','библиография',f'Запись {n}: простая ссылка не найдена; проверить таблицы, диапазоны и сложные ссылки.')
            if entries!=list(range(1,len(entries)+1)): issue('bibliography-order','библиография','Номера записей не образуют последовательность 1..N.')
        else: issue('bibliography-manual','библиография','Не распознана ручная нумерация; проверить список и ссылки вручную.')
    else: issue('bibliography-manual','документ','Заголовок списка источников не распознан; проверить наличие, если требуется.')
    return out


def save_new(d,path):
    if path.suffix.lower()!='.docx': raise ValueError('Выходной файл должен иметь расширение .docx.')
    if path.exists() or path.is_symlink(): raise ValueError('Выходной файл уже существует; выберите другое имя.')
    # Exclusive creation avoids overwriting even if another process creates the path after the check.
    with path.open('xb') as f: d.save(f)


def main():
    ap=argparse.ArgumentParser(description=__doc__); subs=ap.add_subparsers(dest='action',required=True)
    new=subs.add_parser('new'); new.add_argument('--kind',choices=['nir1','nir2','nir3','nir4','vkr'],required=True); new.add_argument('--output',type=Path,required=True)
    fmt=subs.add_parser('format'); fmt.add_argument('input',type=Path); fmt.add_argument('--output',type=Path,required=True)
    au=subs.add_parser('audit'); au.add_argument('input',type=Path); au.add_argument('--json',action='store_true')
    for sp in (new,fmt,au): sp.add_argument('--body-size',choices=(12,14),type=int,default=14)
    a=ap.parse_args()
    try:
        if a.action=='new': save_new(make_new(a.kind,a.body_size),a.output); print(f'Черновой каркас: {a.output}. Заполните поля, замените официальные формы, обновите содержание.'); return 0
        validate_docx(a.input); d=Document(a.input)
        if a.action=='format':
            # Deliberately do not rewrite run-level markup, paragraph overrides, page setup or existing tables.
            configure_styles(d,a.body_size); save_new(d,a.output)
            print(f'Стили настроены в копии: {a.output}. Прямое форматирование, разметка страниц и объекты сохранены; выполните аудит и визуальную проверку.'); return 0
        issues=audit(d,a.body_size)
        result={'scope':'Ограниченный машинный аудит; не сертификат соответствия. Не проверяет реальную пагинацию, все OOXML-каскады, таблицы/рисунки/формулы, факты, оригинальность, подписи и объемы.','issues':issues,'manual_review_required':True}
        if a.json: print(json.dumps(result,ensure_ascii=False,indent=2))
        else:
            print(result['scope']); print(f'Замечаний: {len(issues)}')
            for x in issues: print(f"{x['level']}: {x['where']} — {x['message']}")
        return 1 if any(x['level']=='error' for x in issues) else 0
    except Exception as e:
        print(f'Ошибка: {e}',file=sys.stderr); return 2

if __name__=='__main__': sys.exit(main())
