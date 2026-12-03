"""Compare standalone specifications and nested assemblies without floor assumptions."""
import re
from table_schema import key, mark_key, unit_key, text


def description(source,target,element=1):
    from checker import match_score, params
    score=match_score(source,target['text'])
    if key(source).rstrip(': .')==key(target['text']).rstrip(': .'):score=1
    missing=params(source)-params(target['text'])
    # Preserve dimension order: 500x1000x180 and 1000x500x180 require review.
    dims=lambda s:[re.sub(r'\s+','',m).replace('х','x').replace('×','x').replace(',','.') for m in re.findall(r'\d+(?:[.,]\d+)?(?:\s*[хx×]\s*\d+(?:[.,]\d+)?){1,3}',key(s))]
    dimension_difference=any(d not in dims(target['text']) for d in dims(source))
    fire=lambda s:set(re.findall(r'\bEI(?:S)?\s*\d+',s,re.I))
    fire_difference={re.sub(r'\s+','',v).upper() for v in fire(source)}-{re.sub(r'\s+','',v).upper() for v in fire(target['text'])}
    contradictions=[]
    for left,right in [('левая','правая'),('левый','правый'),('однопольная','двупольная'),('глухая','остекленная')]:
        if (left in key(source) and right in key(target['text']) and left not in key(target['text'])) or (right in key(source) and left in key(target['text']) and right not in key(target['text'])):contradictions.append(left+'/'+right)
    status='difference' if missing or dimension_difference or fire_difference or contradictions else ('match' if score>=.85 else 'review')
    message=('Отличаются числовые характеристики или размеры: '+', '.join(sorted(missing))) if status=='difference' else ('Описание сопоставлено по ключевым словам и числам' if status=='match' else 'Описание отличается или совпало неполностью — проверьте вручную')
    if fire_difference:message+='; огнестойкость: '+', '.join(sorted(fire_difference))
    if contradictions:message+='; исполнение: '+', '.join(contradictions)
    return {'element':element,'pdf':source,'excel':target,'excel_component':target['text'],'status':status,
            'message':message,'score':score,'ambiguous':False}


def quantity(entry,expected,unit,tolerance,label):
    status='review';delta=None;message='Нет числового значения для сравнения'
    if unit_key(entry.get('unit'))!=unit_key(unit):message=f"Единицы отличаются: PDF {unit}, Excel {entry.get('unit')}; преобразование не выполнялось"
    elif expected is not None and entry.get('quantity') is not None:
        delta=round(entry['quantity']-expected,8)
        status='difference' if abs(delta)>tolerance+1e-9 else 'match'
        message='Объём отличается от PDF' if status=='difference' else 'Объём в пределах допуска'
    if entry.get('formula'):message+='; сохранённое значение формулы, без пересчёта'
    return {**entry,'label':label,'pdf_value':expected,'pdf_unit':unit,'delta':delta,'status':status,'message':message}


def embedded_components(work):
    # Components start on a new line or after the wide spacing used in the VOR.
    pattern=r'(?m)(?:^\s*|[ \t]{2,})((?:ПК|ССП|СП|ВР|ДП|ПВ)[А-ЯA-Z]*(?:[-–—][\w.*-]+)?)(?=\s)\s+'
    matches=list(re.finditer(pattern,work['text']))
    result=[]
    for i,m in enumerate(matches):
        chunk=work['text'][m.end():matches[i+1].start() if i+1<len(matches) else len(work['text'])].strip()
        q=re.search(r'Кол\s*-?\s*во\s*,?\s*шт\.?\s*[-–—:]?\s*(\d+(?:[.,]\d+)?)',chunk,re.I)
        if not q:q=re.search(r'(\d+)\s*шт\.?\s*$',chunk,re.I)
        value=float(q[1].replace(',','.')) if q else None
        result.append({**work,'mark':m[1],'text':chunk[:q.start()].strip() if q else chunk,
                       'quantity':value,'unit':'шт','cell':work['text_cell'],'formula':None,'embedded':True})
    return result


def compare_record(record,groups,tolerance):
    from checker import match_score
    item={'pdf':record,'group':None,'composition':[],'quantities':[],'messages':[],'status':'review'}
    candidates=[(i,g) for i,g in enumerate(groups) if g['direction']==record['direction'] and g.get('record_kind')==record['record_kind']]
    if record.get('has_mark',True):
        candidates=[(i,g) for i,g in candidates if mark_key(g['type'])==mark_key(record['type'])]
    else:
        scores=sorted([(match_score(record['name'],g['works'][0]['text']),i,g) for i,g in candidates],key=lambda x:x[0],reverse=True)
        candidates=[(i,g) for score,i,g in scores if score>=.65 and score>=scores[0][0]-.12] if scores else []
    if record.get('manual_group'):
        chosen=record['manual_group']
        candidates=[(i,g) for i,g in enumerate(groups) if g['sheet']==chosen.get('sheet') and g['header_row']==chosen.get('row') and g.get('record_kind')==record['record_kind']]
        item['messages'].append('Соответствие выбрано вручную; проверьте марку и раздел')
    item['candidates']=[{'index':i,'sheet':g['sheet'],'row':g['header_row'],'type':g['type']} for i,g in candidates]
    if len(candidates)!=1:
        item['messages'].append('Позиция не найдена по разделу и точной марке/названию' if not candidates else 'Несколько соответствий — автоматическое сопоставление не выполнено')
        return item,set()
    index,group=candidates[0];item['group']=group
    if record.get('warnings'):item['messages'].append('Есть замечания к извлечению PDF; проверьте источник')
    if not record.get('reviewed'):item['messages'].append('Извлечение PDF ещё не подтверждено пользователем')
    work=group['works'][0]
    if record['record_kind']=='assembly':
        actual=embedded_components(work);used=set()
        for element in record['elements']:
            choices=[(i,w) for i,w in enumerate(actual) if mark_key(w['mark'])==mark_key(element['mark']) and i not in used]
            if len(choices)!=1:
                item['composition'].append({'element':element['number'],'pdf':element['mark']+' '+element['text'],'excel':None,
                    'status':'review','message':'Марка заполнения отсутствует или неоднозначна внутри этой конструкции'});continue
            i,w=choices[0];used.add(i)
            item['composition'].append(description(element['text'],w,element['number']))
            item['quantities'].append(quantity(w,element['quantity'],element['unit'],tolerance,'Заполнение '+element['mark']))
        for i,w in enumerate(actual):
            if i not in used:item['composition'].append({'element':None,'pdf':'','excel':w,'excel_component':w['text'],'status':'review','message':'Заполнение Excel отсутствует среди сопоставленных позиций PDF: '+w['mark']})
        item['quantities'].append(quantity(work,record['area'],'м2',tolerance,'Площадь: ширина × высота × количество конструкций'))
        item['composition'].append(description(record['name'],{**work,'text':work['text'].split('\n')[0]},'Конструкция'))
        parent=group.get('assembly') or {}
        item['quantities'].append(quantity({**work,'cell':work['text_cell'],'quantity':parent.get('count'),'unit':'шт','formula':None,'embedded':True},record['assembly']['count'],'шт',tolerance,'Количество конструкций'))
    else:
        item['composition'].append(description(record['composition'],work))
        measurements=record.get('measurements') or [{'label':'Объём','value':record['area'],'unit':record['unit']}]
        matching=[m for m in measurements if unit_key(m['unit'])==unit_key(work['unit'])]
        for m in matching or measurements[:1]:item['quantities'].append(quantity(work,m['value'],m['unit'],tolerance,m['label']))
        for m in measurements:
            if m not in matching:item['messages'].append(f"Не проверено отдельно: {m['label']} — {m['value']} {m['unit']}. В строке ВОР нет объёма в этой единице.")
    statuses=[v['status'] for v in item['composition']+item['quantities']]
    item['status']='difference' if 'difference' in statuses else ('review' if 'review' in statuses or record.get('warnings') or any(m.startswith('Не проверено') for m in item['messages']) else 'match')
    if record.get('manual_group') and (record.get('has_mark',True) and mark_key(group['type'])!=mark_key(record['type']) or group['direction']!=record['direction']):
        item['messages'].append('Марка или раздел отличаются; ручной выбор не подтверждает их равенство.')
        if item['status']=='match':item['status']='review'
    return item,{index}
