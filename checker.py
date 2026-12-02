"""Conservative, explainable comparison. Never modifies the source workbook."""
import io
import math
import re
from collections import Counter
from difflib import SequenceMatcher

import openpyxl

from extractor import compact, csv_bytes, number


def norm(value):
    text = compact(str(value or '')).lower().replace('ё','е').replace('²','2')
    return re.sub(r'\s+', ' ', text)


def section_key(text):
    text = norm(text)
    if 'фундамент' in text:return 'foundation'
    if 'надземн' in text:return 'above'
    return ''


def read_vor(data):
    book = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=False)
    cached = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    groups=[];warnings=[]
    try:
        for sheet in book:
            rows=list(sheet.iter_rows()); values=list(cached[sheet.title].iter_rows())
            cols=None; direction='';section='';group=None
            for row in rows:
                texts=[norm(c.value) for c in row]
                if 'наименование работ' in texts and 'объем работ' in texts:
                    cols={'text':texts.index('наименование работ'),'quantity':texts.index('объем работ')}
                    cols['unit']=next((i for i,t in enumerate(texts) if t.startswith('ед.')),None)
                    cols['reference']=next((i for i,t in enumerate(texts) if 'ссылки на чертежи' in t),None)
                    continue
                if cols is None:continue
                first=compact(str(row[0].value or ''))
                type_match=re.match(r'^Тип\s+(\d+(?:\.\d+)*)\b',first,re.I)
                if type_match:
                    group=None
                    if direction not in ('Полы','Лестницы'):continue
                    area_match=re.search(r'\(([\d\s.,]+)\s*м[²2]',first)
                    group={'sheet':sheet.title,'header_row':row[0].row,'header_cell':row[0].coordinate,
                           'direction':direction,'section':section,'type':type_match[1],
                           'header_area':number(area_match[1]) if area_match else None,'works':[]}
                    groups.append(group);continue
                text=row[cols['text']].value
                if first and not text:
                    group=None
                    if norm(first).strip('.')=='полы':direction='Полы';section=''
                    elif norm(first).strip('.')=='лестницы':direction='Лестницы';section=''
                    elif section_key(first) and 'полы' in norm(first):section=first
                    else:direction='';section=''
                    continue
                if group is None or not isinstance(text,str):continue
                cell=row[cols['quantity']]
                raw=cell.value
                formula=raw if cell.data_type=='f' else None
                value=values[cell.row-1][cols['quantity']].value if formula else raw
                quantity=float(value) if isinstance(value,(float,int)) and not isinstance(value,bool) else number(str(value or ''))
                unit=row[cols['unit']].value if cols['unit'] is not None else ''
                reference=row[cols['reference']].value if cols['reference'] is not None else ''
                group['works'].append({'row':cell.row,'text':text,'quantity':quantity,'formula':formula,
                                       'cell':cell.coordinate,'text_cell':row[cols['text']].coordinate,
                                       'unit':str(unit or ''),'reference':str(reference or '')})
            if cols is None:warnings.append(f'Лист «{sheet.title}»: не найдены заголовки ВОР, лист не проверен')
    finally:book.close();cached.close()
    if not groups:warnings.append('Не найдены группы типов полов или лестниц. Поддерживается структура ВОР с заголовками «Тип …».')
    return {'groups':groups,'warnings':warnings}


def kind(text):
    t=norm(text)
    for name,pattern in [
        ('structure',r'ж\.?\s*б\.?|железобетон|фундаментн.*плит'),
        ('glue',r'\bкле[йяю]|\bклей'),('primer',r'праймер'),
        ('waterproof',r'гидроизоляц|барьер лайт'),('acoustic',r'звукоизоляц|шуманет'),
        ('film',r'полиэтилен.*плен'),('insulation',r'минераловат|утеплител'),
        ('leveling',r'выравнивающ'),('screed',r'стяжк'),('plywood',r'фанер'),
        ('board',r'инженерн.*доск'),('varnish',r'огнезащит.*лак'),
        ('carpet',r'ковролин'),('linoleum',r'линолеум'),('tile',r'плитк|керамогранит|ступен'),
        ('expanded_clay',r'керамзит'),('polymer',r'полимерн.*покрыт'),('grinding',r'шлифовк'),
    ]:
        if re.search(pattern,t):return name
    return 'other'


def segments(text):
    # Tile/board and adhesive are distinct components of one Excel work item.
    parts=re.split(r'\s+на\s+(?=кле[йюя])',text,flags=re.I)
    return parts


def clean(text):
    t=norm(text).translate(str.maketrans({'х':'x','×':'x','–':'-','—':'-'}))
    t=re.sub(r'(?:гост|ту)\s*[\d\s.-]+','',t)
    return t.replace('или аналог','').replace('армированной','арм').replace('армированная','арм')


def tokens(text):
    return {('клей' if v.startswith('кле') else 'пленка' if v.startswith('плен') else 'плитка' if v.startswith('плитк') else v[:6]) for v in re.findall(r'[a-zа-я]{3,}',clean(text))
            if v not in {'устройство','монтаж','покрытие','покрытий','укладка','обработка','для'}}


def params(text):
    t=clean(text)
    return set(re.findall(r'\d+(?:[.,]\d+)?',t))


def match_score(source,target):
    a,b=tokens(source),tokens(target)
    return len(a&b)/max(1,len(a))


def compare_composition(record,works,exclude_all_structural=False):
    components=[{'work':w,'text':part,'kind':kind(part),'used':False}
                for w in works for part in segments(w['text'])]
    outcomes=[]
    for element in record['elements']:
        text=element['text'];category=kind(text)
        excluded=category=='structure' and (exclude_all_structural or
                  (record['direction']=='Полы' and record['type']=='1.1' and 'фундамент' in norm(text)))
        if excluded:
            outcomes.append({'element':element['number'],'pdf':text,'status':'excluded','message':'Исключено по правилу несущего основания','excel':None});continue
        candidates=sorted([(match_score(text,c['text']),i) for i,c in enumerate(components)
                           if not c['used'] and c['kind']==category],reverse=True)
        if not candidates or candidates[0][0]<.42:
            outcomes.append({'element':element['number'],'pdf':text,'status':'review','message':'Соответствие в Excel не найдено уверенно; проверьте пропуск или объединение работ','excel':None});continue
        score,index=candidates[0];c=components[index];c['used']=True
        missing=sorted(params(text)-params(c['text']))
        uncertain=len(candidates)>1 and score-candidates[1][0]<.08
        status='review' if uncertain or score<.75 else 'match'
        message='Сопоставлено по материалу и ключевым словам; порядок строк не учитывается'
        if missing:
            status='difference';message='В Excel не найдены числовые характеристики PDF: '+', '.join(missing)+' (проверьте размеры, толщину, марку)'
        elif status=='review':message='Неоднозначное или неполное совпадение описания — требуется просмотр'
        outcomes.append({'element':element['number'],'pdf':text,'excel':c['work'],'excel_component':c['text'],
                         'status':status,'message':message,'score':round(score,3)})
    for c in components:
        if not c['used']:
            outcomes.append({'element':None,'pdf':'','excel':c['work'],'excel_component':c['text'],
                             'status':'review','message':'Работа Excel не сопоставлена с элементом PDF'})
    return outcomes


def compare(result, workbook, tolerance=0, exclude_all_structural=False):
    tolerance=float(tolerance)
    if not math.isfinite(tolerance) or tolerance<0:raise ValueError('Допуск должен быть неотрицательным числом')
    report={'items':[],'warnings':workbook['warnings'][:], 'tolerance':tolerance,
            'rules':{'exclude_all_structural':exclude_all_structural,'foundation_1_1_excluded':True},
            'pdf_filename':result['filename'],'unmatched_excel':[]}
    used=set()
    for record in result['records']:
        item={'pdf':record,'group':None,'composition':[],'quantities':[],'messages':[],'status':'review'}
        candidates=[(i,g) for i,g in enumerate(workbook['groups']) if g['direction']==record['direction'] and g['type']==record['type']]
        sk=section_key(record['section'])
        if sk:candidates=[(i,g) for i,g in candidates if section_key(g['section'])==sk]
        if len(candidates)!=1:
            item['messages'].append('Тип не найден в Excel' if not candidates else 'Найдено несколько групп этого типа — требуется ручной выбор')
            report['items'].append(item);continue
        i,group=candidates[0];used.add(i);item['group']=group
        if record['warnings']:item['messages'].append('Есть замечания к извлечению PDF; сначала проверьте источник')
        if not record.get('reviewed'):item['messages'].append('Извлечение PDF ещё не подтверждено пользователем')
        item['composition']=compare_composition(record,group['works'],exclude_all_structural)
        entries=[{'cell':group['header_cell'],'quantity':group['header_area'],'unit':'м2','formula':None,'label':'Заголовок типа'}]
        entries += [dict(w,label=w['text']) for w in group['works']]
        for entry in entries:
            status='review';delta=None;message='Нет числовой площади для сравнения'
            if norm(entry['unit']).replace(' ','') not in ('м2','м^2'):
                message='Единицы отличаются от м²: требуется расчёт преобразования'
            elif record['area'] is not None and entry['quantity'] is not None:
                delta=round(entry['quantity']-record['area'],8)
                status='difference' if abs(delta)>tolerance+1e-9 else 'match'
                message='Объём отличается от PDF' if status=='difference' else 'Объём в пределах допуска'
            if entry.get('formula'):message+='; использовано сохранённое значение формулы Excel (без пересчёта)'
            item['quantities'].append({**entry,'pdf_value':record['area'],'delta':delta,'status':status,'message':message})
        statuses=[x['status'] for x in item['composition']+item['quantities']]
        item['status']='difference' if 'difference' in statuses else ('review' if 'review' in statuses or record['warnings'] else 'match')
        report['items'].append(item)
    for i,g in enumerate(workbook['groups']):
        if i not in used:report['unmatched_excel'].append({'sheet':g['sheet'],'row':g['header_row'],'direction':g['direction'],'type':g['type'],'message':'Не проверено: нет однозначного соответствия в выбранных таблицах PDF'})
    report['summary']=dict(Counter(x['status'] for x in report['items']))
    return report


def report_csv(report):
    rows=[['Раздел','Тип','Лист Excel','Ячейка','Проверка','Статус','PDF','Excel','Разница Excel − PDF','Пояснение']]
    for item in report['items']:
        r=item['pdf'];g=item['group'] or {};base=[r['direction'],r['type'],g.get('sheet','')]
        for c in item['composition']:
            rows.append(base+[(c['excel'] or {}).get('text_cell',''),'Состав',c['status'],c['pdf'],c.get('excel_component',''),'',c['message']])
        for q in item['quantities']:
            rows.append(base+[q['cell'],'Объём',q['status'],q['pdf_value'],q['quantity'],q['delta'],q['message']])
        for m in item['messages']:rows.append(base+['','Примечание',item['status'],'','','',m])
    for g in report['unmatched_excel']:rows.append([g['direction'],g['type'],g['sheet'],str(g['row']),'Охват','Не проверено','','','',g['message']])
    return csv_bytes(rows)
