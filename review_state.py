"""Explicit user acceptance, bound to the exact PDF and comparison values."""
import hashlib
import json
import copy
from collections import Counter

PREFIX='VOR_REVIEW_V1:'


def fingerprint(item):
    r=item['pdf'];g=copy.deepcopy(item.get('group'))
    if g:
        for work in g['works']:
            if work.get('formula'):work['quantity']=None
    value={'pdf':{k:r.get(k) for k in ('source_filename','source_page','direction','section','type','name','composition','area','unit','warnings')},
           'group':g}
    return hashlib.sha256(json.dumps(value,ensure_ascii=False,sort_keys=True,default=str).encode()).hexdigest()


def read_registry(excel):
    sheet=excel.sheets[0]['name'];value=excel.cell(sheet,'Z1').get('value')
    if isinstance(value,str) and value.startswith(PREFIX):
        try:return json.loads(value[len(PREFIX):])
        except (ValueError,TypeError):raise ValueError('Служебные данные Z1 повреждены; очистите их перед продолжением')
    return {}


def write_registry(excel,entries):
    sheet=excel.sheets[0]
    current=excel.cell(sheet['name'],'Z1').get('value')
    if current not in (None,'') and not (isinstance(current,str) and current.startswith(PREFIX)):
        raise ValueError('Z1 уже содержит пользовательские данные. Они не перезаписаны; освободите Z1 для служебных отметок.')
    value=PREFIX+json.dumps(entries,ensure_ascii=False,separators=(',',':')) if entries else None
    if value and len(value)>32767:raise ValueError('Служебные отметки превысили вместимость Z1')
    # Expand only this explicitly reserved column; ordinary cell validation still applies.
    sheet['columns']=max(sheet['columns'],26)
    excel.edit(sheet['name'],'Z1',{'kind':'text' if value else 'blank','value':value})


def accept(excel,item):
    entries=read_registry(excel);key=fingerprint(item);cells=[]
    original_fills={(name,cell):fill for entry in entries.values() for name,cell,fill in entry.get('cells',[])}
    if item.get('group'):
        g=item['group'];sheet=g['sheet'];end=max([g['header_row']]+[w['row'] for w in g['works']])
        cells=[(sheet,f'A{row}',original_fills.get((sheet,f'A{row}'),excel.sheet(sheet)['cells'].get(f'A{row}',{}).get('fill'))) for row in range(g['header_row'],end+1)]
    entries[key]={'cells':cells};write_registry(excel,entries)


def clear(excel):
    sheet=excel.sheets[0]['name'];value=excel.cell(sheet,'Z1').get('value')
    if not isinstance(value,str) or not value.startswith(PREFIX):return
    try:entries=read_registry(excel)
    except ValueError:entries={}
    for entry in entries.values():
        for name,cell,fill in entry.get('cells',[]):excel.marks.setdefault(name,{})[cell]='restore:'+str(fill or '')
    write_registry(excel,{})


def apply(excel,report):
    entries=read_registry(excel)
    checked={(i['group']['sheet'],f"A{i['group']['header_row']}") for i in report['items'] if i.get('group')}
    for entry in entries.values():
        cells=entry.get('cells',[])
        if cells and tuple(cells[0][:2]) in checked:
            for name,cell,fill in cells:excel.marks.setdefault(name,{})[cell]='restore:'+str(fill or '')
    for item in report['items']:
        if fingerprint(item) in entries and item['status'] in ('review','difference'):
            item['original_status']=item['status'];item['status']='accepted';item['accepted']=True
    report['summary']=dict(Counter(i['status'] for i in report['items']))
