"""Human-readable, source-scoped review notes in Excel column Y."""
import hashlib
import re

MARKER=re.compile(r'(?:\n\n)?\[ВОР:([a-f0-9]{16})\]\n')


def split(value):
    value=str(value or '');matches=list(MARKER.finditer(value))
    return value[:matches[0].start()] if matches else value,{
        m[1]:value[m.end():matches[i+1].start() if i+1<len(matches) else len(value)] for i,m in enumerate(matches)}


def write(excel,sheet,address,value):
    current=excel.cell(sheet,address)
    if current.get('kind') not in ('text','blank') and current.get('value') is not None:return False
    excel.sheet(sheet)['columns']=max(25,excel.sheet(sheet)['columns'])
    try:excel.validate(sheet,address)
    except ValueError:return False
    patch={'kind':'text' if value else 'blank','value':value or None}
    if current.get('value')!=patch['value']:
        excel.note_patches.setdefault(sheet,{})[address]=patch;excel.revision+=1
    return True


def annotate(excel,report):
    updates={}
    for item in report['items']:
        g=item.get('group');r=item['pdf']
        if not g:continue
        source=f"{r.get('source_filename') or report.get('pdf_filename','PDF')} · стр. {r.get('source_page',r.get('page',1))} · {r['direction']} · {r['type']}"
        key=hashlib.sha256(source.encode()).hexdigest()[:16]
        rows={g['header_row']}|{w['row'] for w in g['works']}
        for row in rows:updates.setdefault((g['sheet'],f'Y{row}'),{})[key]=[]
        def add(row,message):updates.setdefault((g['sheet'],f'Y{row}'),{}).setdefault(key,[]).append(source+'\n'+message)
        if item.get('accepted'):
            add(g['header_row'],'ПРИНЯТО ПОЛЬЗОВАТЕЛЕМ: замечания пропущены, значения не исправлены.');continue
        for q in item['quantities']:
            if q['status'] not in ('difference','review'):continue
            row=int(re.search(r'\d+$',q['cell'])[0])
            add(row,('ОШИБКА: ' if q['status']=='difference' else 'ВНИМАНИЕ: ')+q['message']+f"; PDF: {q.get('pdf_value')}; Excel: {q.get('quantity')}; ячейка {q['cell']}")
        for c in item['composition']:
            if c['status'] not in ('difference','review'):continue
            cell=(c.get('excel') or {}).get('text_cell');row=int(re.search(r'\d+$',cell)[0]) if cell else g['header_row']
            add(row,('ОШИБКА: ' if c['status']=='difference' else 'ВНИМАНИЕ: ')+c['message']+(f'; ячейка {cell}' if cell else '')+f"; PDF: {c.get('pdf','')}")
        if item['status'] in ('review','difference'):
            for message in r.get('warnings',[])+item.get('messages',[]):add(g['header_row'],'ВНИМАНИЕ: '+message)
    for (sheet,address),replacements in updates.items():
        base,notes=split(excel.cell(sheet,address).get('value'))
        for key,messages in replacements.items():
            if messages:notes[key]='\n'.join(dict.fromkeys(messages))
            else:notes.pop(key,None)
        value=base+''.join(f'\n\n[ВОР:{key}]\n{text}' for key,text in notes.items())
        if len(value)>32767 or not write(excel,sheet,address,value):report['warnings'].append(f'Замечания не записаны в {sheet}!{address}: ячейка недоступна или текст слишком длинный.')


def clear(excel):
    for sheet in excel.sheets:
        addresses=set(sheet['cells'])|set(excel.note_patches.get(sheet['name'],{}))|set(excel.patches.get(sheet['name'],{}))
        for address in addresses:
            if not re.fullmatch(r'Y\d+',address):continue
            value=excel.cell(sheet['name'],address).get('value');base,notes=split(value)
            if notes:write(excel,sheet['name'],address,base)
    excel.suppress_notes_once=True
