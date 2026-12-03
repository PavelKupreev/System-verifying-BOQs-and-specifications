"""Preview numeric-only changes; no free-form text rewriting or formula evaluation."""
import re

from checker import params

NUM=r'\d+(?:[.,]\d+)?'
DIMENSIONS=re.compile(rf'(?<![\w])(?P<value>{NUM}(?:\s*[xх×]\s*{NUM}){{1,3}})',re.I)
MEASURES=re.compile(rf'(?<![\wх×])(?P<value>{NUM}(?:\s*[-–—]\s*{NUM})?)\s*(?P<unit>мкм|мм)\b',re.I)
MODELS=re.compile(r'(?<!\w)(?P<prefix>CM|СМ|CМ|СM|RAL|Weber|[МM](?=\d{2,})|[ВB](?=\d{3}))\s*(?P<value>\d+)',re.I)


def numeric_fields(text):
    fields={};occupied=[]
    for regex,kind in [(DIMENSIONS,'dimensions'),(MEASURES,'measure'),(MODELS,'model')]:
        for match in regex.finditer(text):
            start,end=match.span('value')
            if any(start<b and end>a for a,b in occupied):continue
            qualifier=(match.groupdict().get('unit') or match.groupdict().get('prefix') or '').lower()
            qualifier=qualifier.translate(str.maketrans({'м':'m','с':'c','в':'b'})) if kind=='model' else qualifier
            fields.setdefault((kind,qualifier),[]).append({'start':start,'end':end,'value':match['value']})
            occupied.append((start,end))
    return fields


def canonical(value):
    return re.sub(r'\s+','',value.lower()).translate(str.maketrans({'х':'x','×':'x',',':'.','–':'-','—':'-'}))


def replacements(source,target):
    changes=[];warnings=[];expected=numeric_fields(source);actual=numeric_fields(target)
    for kind,fields in expected.items():
        candidates=actual.get(kind,[])
        if len(fields)!=len(candidates):
            warnings.append('Неоднозначное количество численных параметров: '+kind[0]);continue
        if len(fields)>1:
            if [canonical(f['value']) for f in fields]!=[canonical(f['value']) for f in candidates]:
                warnings.append('Несколько однотипных параметров: соответствие нужно проверить вручную ('+kind[0]+')')
            continue
        for left,right in zip(fields,candidates):
            if canonical(left['value'])!=canonical(right['value']):
                changes.append((right['start'],right['end'],left['value']))
    return changes,warnings


def plan_for_item(item,excel):
    plan={'changes':[],'skipped':[]}
    if item.get('accepted'):return plan
    group=item.get('group')
    if not group:return plan
    if item['pdf'].get('record_kind')=='assembly':
        plan['skipped'].append('Заполнения и количества витража находятся внутри одной текстовой ячейки. Проверьте и отредактируйте её вручную; формула площади сохраняется.')
        return plan
    if item['pdf'].get('warnings'):
        plan['skipped'].append('Есть замечания к извлечению PDF: сначала исправьте их.');return plan
    sheet=group['sheet'];updates={};text_edits={}

    def propose(cell,after,reason):
        before=excel.cell(sheet,cell)
        if before.get('kind')=='formula':
            plan['skipped'].append(cell+': формула сохранена, проверьте расчёт вручную');return
        if before['kind']==after['kind'] and before['value']==after['value']:return
        existing=updates.get(cell)
        if existing and existing['after']!=after:
            raise ValueError('Противоречивые предложения для ячейки '+cell)
        updates[cell]={'sheet':sheet,'cell':cell,'before':{'kind':before['kind'],'value':before['value']},'after':after,'reason':reason}

    for q in item['quantities']:
        if q['status']!='difference' or q.get('pdf_value') is None:continue
        cell=q['cell'];before=excel.cell(sheet,cell);value=q['pdf_value']
        if before['kind']=='formula':
            plan['skipped'].append(cell+': формула не заменяется числом');continue
        if cell==group['header_cell']:
            text=str(before['value']);matches=list(re.finditer(r'\((?P<value>[\d\s.,]+)\s*м[²2]',text,re.I))
            if len(matches)!=1:
                plan['skipped'].append(cell+': площадь в заголовке неоднозначна');continue
            a,b=matches[0].span('value')
            leading=text[a:b][:len(text[a:b])-len(text[a:b].lstrip())]
            trailing=text[a:b][len(text[a:b].rstrip()):]
            propose(cell,{'kind':'text','value':text[:a]+leading+str(value).replace('.',',')+trailing+text[b:]},'Площадь в заголовке типа')
        elif before['kind']=='number':
            propose(cell,{'kind':'number','value':value},'Объём работы из PDF в той же единице измерения')
            calc=q.get('calculation_cell')
            if calc:
                cached=excel.cell(sheet,calc)
                if cached['kind']=='number' and abs(cached['value']-q['quantity'])<1e-9:
                    propose(calc,{'kind':'number','value':value},'Число в расчётной колонке, равное прежнему объёму')
                elif cached['kind']=='formula':plan['skipped'].append(calc+': формула расчёта сохранена')
                elif cached['kind']!='blank':plan['skipped'].append(calc+': расчётная колонка отличается от объёма, проверьте её вручную')
        else:plan['skipped'].append(cell+': объём записан не числом')

    for component in item['composition']:
        if component['status']!='difference' or not component.get('excel'):continue
        if component.get('ambiguous') or component.get('score',0)<.75:
            plan['skipped'].append('Элемент '+str(component['element'])+': неуверенное соответствие');continue
        cell=component['excel']['text_cell'];current=excel.cell(sheet,cell)
        if current['kind']!='text':continue
        full=str(current['value']);target=component.get('excel_component','')
        if not target or full.count(target)!=1:
            plan['skipped'].append(cell+': фрагмент описания неоднозначен');continue
        changes,warnings=replacements(component['pdf'],target)
        offset=full.index(target)
        text_edits.setdefault(cell,[]).extend((a+offset,b+offset,v) for a,b,v in changes)
        plan['skipped'].extend(cell+': '+w for w in warnings)
        updated=target
        for a,b,v in sorted(changes,reverse=True):updated=updated[:a]+v+updated[b:]
        if params(component['pdf'])-params(updated):
            plan['skipped'].append(cell+': часть численных характеристик требует ручной проверки')
    for cell,changes in text_edits.items():
        changes=sorted(set(changes))
        if any(a[1]>b[0] for a,b in zip(changes,changes[1:])):
            plan['skipped'].append(cell+': пересекающиеся предложения, описание не изменено');continue
        value=str(excel.cell(sheet,cell)['value'])
        for a,b,v in reversed(changes):value=value[:a]+v+value[b:]
        propose(cell,{'kind':'text','value':value},'Численные характеристики: размеры, толщина или числовая часть марки')
    for cell,change in updates.items():
        try:excel.validate(sheet,cell)
        except ValueError as error:plan['skipped'].append(cell+': '+str(error));continue
        plan['changes'].append(change)
    plan['skipped']=list(dict.fromkeys(plan['skipped']))
    return plan


def attach_plans(report,excel):
    report['revision']=excel.revision
    for item in report['items']:item['auto_plan']=plan_for_item(item,excel)
    report['bulk_plan']=combine_plans(report)
    return report


def combine_plans(report):
    """Deduplicate identical edits; skip whole items with conflicting shared cells."""
    proposals={};owners={};skipped=[];blocked=set()
    for i,item in enumerate(report['items']):
        plan=item['auto_plan'];group=item.get('group')
        label=item['pdf'].get('type',item['pdf']['id'])
        skipped.extend(label+': '+s for s in plan['skipped'])
        if item['status']!='match' and not plan['changes'] and not plan['skipped']:skipped.append(label+': нет однозначного автоматического исправления; требуется ручная проверка')
        if group:
            cells={q['cell'] for q in item['quantities']}|{c['excel']['text_cell'] for c in item['composition'] if c.get('excel')}
            for cell in cells:owners.setdefault((group['sheet'],cell),set()).add(i)
        for change in plan['changes']:proposals.setdefault((change['sheet'],change['cell']),[]).append((i,change))
    for cell,entries in proposals.items():
        proposed={i for i,c in entries}
        if any(c['after']!=entries[0][1]['after'] or c['before']!=entries[0][1]['before'] for i,c in entries) or owners.get(cell,set())-proposed:
            blocked.update(proposed);skipped.append(f'{cell[0]}!{cell[1]}: противоречивые или пересекающиеся проверки; связанные исправления пропущены')
    changes={}
    for entries in proposals.values():
        for i,change in entries:
            if i not in blocked:changes[(change['sheet'],change['cell'])]=change
    return {'changes':list(changes.values()),'skipped':list(dict.fromkeys(skipped))}
