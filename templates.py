"""Persistent local parsing templates. Loading a template only proposes field settings."""
import json
import os
import copy
from pathlib import Path
from table_schema import key

STORE=Path(__file__).parent/'data'/'table_templates.json'
ROLES=('mark','name','volume','note')


def read_templates(path=None):
    path=Path(path or STORE)
    if not path.exists():return []
    try:
        data=json.loads(path.read_text(encoding='utf-8'))
        if data.get('version')!=1 or not isinstance(data.get('templates'),list):raise ValueError()
        return data['templates']
    except (ValueError,TypeError,AttributeError) as exc:
        raise ValueError('Файл шаблонов повреждён. Существующий файл не перезаписан.') from exc


def save_template(name,settings,rows,path=None):
    name=str(name).strip()
    if not name or len(name)>100:raise ValueError('Введите название шаблона длиной до 100 символов')
    header=int(settings['header'])-1
    if not 0<=header<len(rows)-1:raise ValueError('Некорректная строка заголовков')
    count=max(map(len,rows));columns={};selected=[]
    for role in ROLES:
        index=int(settings.get(role,-1))
        if not (-1<=index<count) or (role in ('name','volume') and index<0):raise ValueError('Проверьте выбранные столбцы')
        if index>=0:selected.append(index)
        columns[role]={'index':index,'header':key(rows[header][index]) if 0<=index<len(rows[header]) else ''}
    if len(set(selected))!=len(selected):raise ValueError('Выберите разные столбцы')
    if not str(settings.get('unit','')).strip() or not settings.get('direction'):raise ValueError('Укажите единицу и выберите раздел ВОР')
    template={'name':name,'header':header+1,'columns':columns,'unit':str(settings['unit']).strip(),
              'direction':settings['direction'],'layers':bool(settings.get('layers'))}
    templates=read_templates(path)
    existing=next((i for i,t in enumerate(templates) if key(t['name'])==key(name)),None)
    if existing is None:templates.append(template)
    else:templates[existing]=template
    target=Path(path or STORE);target.parent.mkdir(parents=True,exist_ok=True)
    temporary=target.with_suffix('.tmp')
    temporary.write_text(json.dumps({'version':1,'templates':templates},ensure_ascii=False,indent=2),encoding='utf-8')
    os.replace(temporary,target)
    return templates


def resolve_template(template,rows):
    expected=[v['header'] for v in template['columns'].values() if v['index']>=0 and v['header']]
    matches=[i for i,row in enumerate(rows[:20]) if expected and all(h in [key(v) for v in row] for h in expected)]
    warnings=[]
    if len(matches)>1:raise ValueError('Найдено несколько строк заголовков. Настройте столбцы вручную.')
    header=matches[0] if matches else template['header']-1
    if not 0<=header<len(rows)-1:raise ValueError('В таблице нет сохранённой строки заголовков')
    headers=[key(v) for v in rows[header]];count=max(map(len,rows))
    settings={k:template[k] for k in ('unit','direction','layers')};settings['header']=header+1
    for role,column in template['columns'].items():
        index=column['index'];name=column['header']
        if index<0:settings[role]=-1;continue
        candidates=[i for i,h in enumerate(headers) if name and h==name]
        if len(candidates)>1:raise ValueError('Неоднозначный заголовок «'+name+'»: выберите столбец вручную')
        if candidates:index=candidates[0]
        else:warnings.append(f'«{name or role}»: использован номер столбца {index+1}; проверьте назначение')
        if index>=count:raise ValueError('В новой таблице недостаточно столбцов для шаблона')
        settings[role]=index
    selected=[settings[r] for r in ROLES if settings[r]>=0]
    if len(set(selected))!=len(selected):raise ValueError('Шаблон назначил один столбец нескольким полям. Настройте их вручную.')
    return {'settings':settings,'warnings':warnings}


def apply_settings(result,table_id,settings):
    from table_schema import schema_records
    table=next(t for t in result['tables'] if t['id']==table_id)
    count=max(map(len,table['rows']));header=int(settings['header'])-1
    columns={role:int(settings.get(role,-1)) for role in ROLES}
    if not 0<=header<len(table['rows'])-1 or any(not -1<=v<count for v in columns.values()) or any(columns[r]<0 for r in ('name','volume')):
        raise ValueError('Проверьте строку заголовков и номера столбцов')
    selected=[v for v in columns.values() if v>=0]
    if len(set(selected))!=len(selected):raise ValueError('Выберите разные столбцы')
    if not settings.get('unit') or not settings.get('direction'):raise ValueError('Укажите единицу и раздел ВОР')
    table['schema_override']={'header':header,'name':columns['name'],'mark':columns['mark'] if columns['mark']>=0 else None,
        'note':columns['note'] if columns['note']>=0 else None,'designation':None,'unit':None,
        'measures':{columns['volume']:('Объём',settings['unit'])},'layers':bool(settings.get('layers'))}
    table['direction_override']=settings['direction'];table['warnings']=[]
    page=next(p for p in result['pages'] if p['number']==table['page']);x,y=page['bbox'][:2]
    records=schema_records(table,table['row_boxes'],lambda b:[(b[0]-x)/page['width'],(b[1]-y)/page['height'],(b[2]-x)/page['width'],(b[3]-y)/page['height']])
    if not records:raise ValueError('По настройкам шаблона не распознаны строки. Проверьте столбцы.')
    old=[r for r in result['records'] if r['table_id']==table_id]
    offset=next((i for i,r in enumerate(result['records']) if r['table_id']==table_id),len(result['records']))
    result['records']=[r for r in result['records'] if r not in old]
    result['records'][offset:offset]=records


def auto_apply_templates(result,directions=None,path=None):
    try:templates=read_templates(path)
    except (ValueError,OSError) as error:
        result['warnings'].append('Автошаблоны: '+str(error));return result
    for table_id in [t['id'] for t in result['tables']]:
        table=next(t for t in result['tables'] if t['id']==table_id)
        matches=[t for t in templates if key(t['name'])==key(table['title'])]
        if not matches:continue
        try:
            if len(matches)!=1:raise ValueError('Несколько шаблонов с одинаковым названием')
            resolved=resolve_template(matches[0],table['rows'])
            if resolved['warnings']:raise ValueError('Заголовки отличаются; требуется ручная проверка назначения столбцов')
            if directions is not None and resolved['settings']['direction'] not in directions:raise ValueError('Раздел шаблона отсутствует в загруженной ВОР')
            if any(r.get('record_kind')=='assembly' and (r['table_id']==table_id or any(p['table_id']==table_id for p in r.get('source_parts',[]))) for r in result['records']):
                raise ValueError('Вложенные конструкции с продолжениями: используйте автоматический разбор витражей или ручную настройку')
            candidate=copy.deepcopy(result);apply_settings(candidate,table_id,resolved['settings'])
            target=next(t for t in candidate['tables'] if t['id']==table_id);target['auto_template']=matches[0]['name']
            result=candidate
        except ValueError as error:
            message='Шаблон «'+matches[0]['name']+'» не применён: '+str(error)
            table['warnings'].append(message);result['warnings'].append(message)
    return result
