"""Editable session over an original XLSX; source bytes are never overwritten."""
import datetime
import io
import math
import re
import zipfile
from xml.etree import ElementTree as ET

import openpyxl
from openpyxl.styles import PatternFill
from openpyxl.workbook.properties import CalcProperties

MAX_CELLS = 250_000
COLORS = {'difference': 'FFFFD9D9', 'review': 'FFFFF0BD', 'verified': 'FFC6EFCE', 'accepted': 'FFC6EFCE', 'corrected': 'FFC6EFCE', 'auto_changed': 'FFBFE5FF', 'manual_changed': 'FFBFE5FF'}


def section_ranges(sheet):
    """Find real heading rows; numbered subheadings remain inside their parent."""
    headings=[];table_started=False
    for r in range(1,sheet['rows']+1):
        a=str(sheet['cells'].get(f'A{r}',{}).get('value') or '').strip()
        b=str(sheet['cells'].get(f'B{r}',{}).get('value') or '').strip()
        if 'наименование работ' in b.lower():table_started=True;continue
        from table_schema import direction
        if table_started and b and direction(b) in ('Отливы','Воронки','Водосточные трубы','Металлические лестницы','Вертикальные лестницы') and not sheet['cells'].get(f'C{r}',{}).get('value') and not sheet['cells'].get(f'D{r}',{}).get('value'):
            a=b;b=''
        if not table_started or not a or b or re.match(r'^Тип\s',a,re.I):continue
        if re.match(r'^\d+[.)]\s',a):continue
        if headings and headings[-1]['name']=='Полы' and re.match(r'^Полы\s+(по|надземн)',a,re.I):continue
        if not re.search('[А-Яа-я]',a):continue
        # Footer/signature rows are boundaries, not work sections.
        if re.match(r'^(ГИП|ГАП|Составил|Проверил|Согласовал)\b',a,re.I):
            headings.append({'name':None,'start':r});continue
        headings.append({'name':a.rstrip('. '),'start':r})
    for i,heading in enumerate(headings):
        heading['end']=(headings[i+1]['start']-1) if i+1<len(headings) else sheet['rows']
        heading['id']=str(heading['start'])
    return [h for h in headings if h['name']]


def load_excel(data):
    from checker import read_vor
    return inspect_excel(data), read_vor(data)


def encode(value, data_type='s'):
    if value is None:return {'kind':'blank','value':None}
    if isinstance(value, bool):return {'kind':'boolean','value':value}
    if isinstance(value,(datetime.datetime,datetime.date,datetime.time)):
        return {'kind':'date','value':value.isoformat()}
    if isinstance(value,(int,float)):
        return {'kind':'number','value':value}
    return {'kind':'formula' if data_type=='f' else 'text','value':str(value)}


def typed(patch):
    kind=patch.get('kind');value=patch.get('value')
    if kind=='blank':return None
    if kind=='number':
        value=float(str(value).replace(',','.'))
        if not math.isfinite(value):raise ValueError('Число должно быть конечным')
        return value
    if kind=='boolean':
        if not isinstance(value,bool):raise ValueError('Ожидается логическое значение')
        return value
    if kind=='date':
        return datetime.datetime.fromisoformat(value)
    if kind in ('text','formula'):
        value=str(value)
        if len(value)>32767:raise ValueError('Текст ячейки превышает лимит Excel')
        if kind=='formula' and not value.startswith('='):raise ValueError('Формула должна начинаться с =')
        return value
    raise ValueError('Неизвестный тип значения ячейки')


def inspect_excel(data):
    book=openpyxl.load_workbook(io.BytesIO(data),data_only=False)
    sheets=[]
    try:
        total=sum(s.max_row*s.max_column for s in book)
        if total>MAX_CELLS:raise ValueError(f'Книга слишком велика для этой версии редактора: более {MAX_CELLS} ячеек с учётом используемого диапазона.')
        for sheet in book:
            cells={}
            for row in sheet:
                for cell in row:
                    if cell.value is None:continue
                    value=encode(cell.value,cell.data_type)
                    color=cell.fill.fgColor
                    value['fill']=color.rgb[-6:] if cell.fill.patternType=='solid' and color.type=='rgb' else None
                    value['bold']=bool(cell.font.bold)
                    value['format']=cell.number_format
                    cells[cell.coordinate]=value
            info={'name':sheet.title,'rows':sheet.max_row,'columns':sheet.max_column,
                           'cells':cells,'merged':[str(m) for m in sheet.merged_cells.ranges],
                           'protected':bool(sheet.protection.sheet),'state':sheet.sheet_state}
            info['sections']=section_ranges(info)
            sheets.append(info)
        return sheets
    finally:book.close()


def export_excel(original, patches, marks, include_marks=True):
    book=openpyxl.load_workbook(io.BytesIO(original),data_only=False)
    try:
        for sheet, changes in patches.items():
            for coordinate, patch in changes.items():
                cell=book[sheet][coordinate]
                cell.value=typed(patch)
                if patch['kind']=='text':cell.data_type='s'
        for sheet, cells in marks.items():
            for coordinate, status in cells.items():
                if status.startswith('restore:'):
                    color=status.split(':',1)[1]
                    book[sheet][coordinate].fill=PatternFill('solid',fgColor=color) if color else PatternFill()
                elif include_marks and status in COLORS:
                    book[sheet][coordinate].fill=PatternFill('solid',fgColor=COLORS[status])
        book.calculation=CalcProperties(calcMode='auto',fullCalcOnLoad=True,forceFullCalc=True)
        empty_strings={i:[c.coordinate for row in sheet for c in row if c.value=='']
                       for i,sheet in enumerate(book.worksheets,1)}
        output=io.BytesIO();book.save(output)
        # openpyxl otherwise serializes explicit empty strings as blank cells,
        # which changes their type and can affect ISBLANK in unrelated formulas.
        namespace='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
        ET.register_namespace('',namespace)
        ET.register_namespace('r','http://schemas.openxmlformats.org/officeDocument/2006/relationships')
        preserved=io.BytesIO()
        with zipfile.ZipFile(io.BytesIO(output.getvalue())) as source, zipfile.ZipFile(preserved,'w',zipfile.ZIP_DEFLATED) as target:
            for entry in source.infolist():
                payload=source.read(entry.filename)
                match=re.fullmatch(r'xl/worksheets/sheet(\d+)\.xml',entry.filename)
                addresses=empty_strings.get(int(match[1]),[]) if match else []
                if addresses:
                    root=ET.fromstring(payload)
                    wanted=set(addresses)
                    for cell in root.iter('{'+namespace+'}c'):
                        if cell.get('r') not in wanted:continue
                        for child in list(cell):cell.remove(child)
                        cell.set('t','inlineStr')
                        text=ET.SubElement(ET.SubElement(cell,'{'+namespace+'}is'),'{'+namespace+'}t')
                        text.text=''
                    payload=ET.tostring(root,encoding='utf-8')
                target.writestr(entry,payload)
        return preserved.getvalue()
    finally:book.close()


class ExcelSession:
    def __init__(self,data,name,sheets):
        self.original=data;self.name=name;self.sheets=sheets
        self.patches={};self.marks={};self.revision=0;self.history=[]
        self.note_patches={}
        self.pdf_tooltips={}
        self.groups=None
        self.block_checks={};self.corrected_rows={};self.auto_cells={}
        self.manual_cells={}

    def meta(self):
        from table_schema import direction
        directions={direction(s['name']) for sheet in self.sheets for s in sheet.get('sections',[])}
        return {'name':self.name,'revision':self.revision,
                'directions':sorted(directions),
                'changes':sum(len(c) for c in self.export_patches().values()),
                'sheets':[{k:v for k,v in s.items() if k!='cells'} for s in self.sheets]}

    def sheet(self,name):
        sheet=next((s for s in self.sheets if s['name']==name),None)
        if sheet is None:raise ValueError('Лист Excel не найден')
        return sheet

    def cell(self,sheet,coordinate):
        return self.note_patches.get(sheet,{}).get(coordinate,self.patches.get(sheet,{}).get(coordinate,self.sheet(sheet)['cells'].get(coordinate,{'kind':'blank','value':None})))

    def export_patches(self):
        return {name:{**self.patches.get(name,{}),**self.note_patches.get(name,{})} for name in set(self.patches)|set(self.note_patches)}

    def validate(self,sheet,coordinate):
        info=self.sheet(sheet)
        if info['protected']:raise ValueError('Лист защищён от редактирования')
        if not re.fullmatch(r'[A-Z]{1,3}[1-9]\d{0,6}',coordinate):raise ValueError('Некорректный адрес ячейки')
        row,col=openpyxl.utils.cell.coordinate_to_tuple(coordinate)
        if row>info['rows'] or col>info['columns']:raise ValueError('Ячейка вне используемого диапазона')
        for merged in info['merged']:
            a,b,c,d=openpyxl.utils.cell.range_boundaries(merged)
            if a<=col<=c and b<=row<=d and (col,row)!=(a,b):
                raise ValueError('Редактируйте левую верхнюю ячейку объединённого диапазона '+merged)

    def edit(self,sheet,coordinate,patch,keep_mark=True,manual=False):
        self.validate(sheet,coordinate)
        converted=typed(patch)
        before=self.cell(sheet,coordinate)
        self.pdf_tooltips.get(sheet,{}).pop(coordinate,None)
        self.note_patches.get(sheet,{}).pop(coordinate,None)
        original=self.sheet(sheet)['cells'].get(coordinate,{'kind':'blank','value':None})
        patch={k:patch[k] for k in ('kind','value')}
        if patch['kind'] in ('number','blank','boolean'):patch['value']=converted
        if patch['kind']==original['kind'] and patch['value']==original['value']:
            self.patches.setdefault(sheet,{}).pop(coordinate,None)
        else:self.patches.setdefault(sheet,{})[coordinate]=patch
        if not keep_mark:self.marks.setdefault(sheet,{}).pop(coordinate,None)
        self.auto_cells.setdefault(sheet,set()).discard(coordinate)
        self.manual_cells.setdefault(sheet,set()).discard(coordinate)
        if self.marks.get(sheet,{}).get(coordinate) in ('auto_changed','manual_changed'):self.marks[sheet].pop(coordinate,None)
        row=openpyxl.utils.cell.coordinate_to_tuple(coordinate)[0]
        for key,block in list(self.block_checks.items()):
            if block['sheet']==sheet and block['start']<=row<=block['end']:
                for r in range(block['start'],block['end']+1):
                    if self.marks.get(sheet,{}).get(f'A{r}')=='verified':self.marks[sheet].pop(f'A{r}',None)
                self.block_checks.pop(key,None)
        self.corrected_rows.setdefault(sheet,set()).discard(row)
        if self.marks.get(sheet,{}).get(f'A{row}')=='corrected':self.marks[sheet].pop(f'A{row}',None)
        self.revision+=1;self.groups=None
        if manual and coordinate in self.patches.get(sheet,{}):
            self.manual_cells[sheet].add(coordinate)
            self.marks.setdefault(sheet,{})[coordinate]='manual_changed'
        self.history.append({'sheet':sheet,'cell':coordinate,'before':before,'after':patch})

    def view(self,name,start=1,count=50,section=None,whole_section=False):
        sheet=self.sheet(name);lo,hi=1,sheet['rows']
        selected=None
        if section:
            selected=next((s for s in sheet.get('sections',[]) if s['id']==str(section)),None)
            if selected is None:raise ValueError('Раздел Excel не найден')
            lo,hi=selected['start'],selected['end']
        count=max(1,min(1000,int(count)))
        start=max(lo,min(int(start),hi))
        if whole_section:
            if not selected:raise ValueError('Выберите раздел для полного отображения')
            start=lo;count=hi-lo+1
            if count*sheet['columns']>50000:raise ValueError('Раздел слишком велик для полного просмотра: выберите постраничный режим.')
        rows=[]
        for r in range(start,min(hi+1,start+count)):
            cells=[]
            for c in range(1,sheet['columns']+1):
                address=f'{openpyxl.utils.get_column_letter(c)}{r}'
                base=sheet['cells'].get(address,{})
                cells.append({**base,**self.cell(name,address),'address':address,
                              'edited':address in self.patches.get(name,{}) or address in self.note_patches.get(name,{}),
                              'pdf_tooltip':self.pdf_tooltips.get(name,{}).get(address,''),
                              'mark':self.marks.get(name,{}).get(address)})
            rows.append({'number':r,'cells':cells})
        return {'rows':rows,'start':start,'total':sheet['rows'],'name':name,
                'range_start':lo,'range_end':hi,'count':count,'section':selected,'whole_section':whole_section,
                'columns':[openpyxl.utils.get_column_letter(c) for c in range(1,sheet['columns']+1)],
                'merged':sheet['merged'],'meta':self.meta()}

    def annotate(self,report):
        from review_state import apply
        apply(self,report)
        pending={}
        tooltips={}
        accepted_cells=set()
        blocks={}
        for item in report['items']:
            if not item['group']:continue
            sheet=item['group']['sheet'];changes=pending.setdefault(sheet,{})
            group=item['group'];start=group['header_row'];end=max([start]+[w['row'] for w in group['works']])
            key=(sheet,start)
            block=blocks.setdefault(key,{'sheet':sheet,'start':start,'end':end,'matches':True})
            block['matches']=block['matches'] and item['status'] in ('match','accepted')
            entries=[(q['cell'],q['status']) for q in item['quantities']]
            entries += [(c['excel']['text_cell'],c['status']) for c in item['composition'] if c.get('excel')]
            if item.get('accepted'):
                accepted_cells.update((sheet,cell) for cell,status in entries)
                entries=[(cell,'match') for cell,status in entries]
            record=item['pdf']
            source=f"{record.get('source_filename') or report.get('pdf_filename','PDF')} · стр. {record.get('source_page',record.get('page',1))} · {record['type']}"
            def add_tip(cell,value):
                tooltips.setdefault((sheet,cell),[]).append(source+'\n'+value)
            for c in item['composition']:
                if c.get('excel') and c['status'] in ('difference','review'):
                    add_tip(c['excel']['text_cell'],'В PDF:\n'+str(c.get('pdf') or 'Соответствующий элемент в PDF не найден'))
            for q in item['quantities']:
                if q['status'] not in ('difference','review'):continue
                value=q.get('pdf_value');unit=q.get('pdf_unit') or record.get('unit','')
                raw=next((m['raw'] for m in record.get('measurements',[]) if m.get('value')==value and m.get('unit')==unit),None)
                if raw is None and record.get('area')==value:raw=record.get('area_raw')
                displayed=raw if raw is not None else str(value) if value is not None else 'Значение не распознано'
                add_tip(q['cell'],'В PDF — '+str(q.get('label') or 'Объём')+':\n'+displayed+' '+unit)
            for cell,status in entries:
                rank={'match':0,'excluded':0,'review':1,'difference':2}
                if cell not in changes or rank.get(status,0)>rank.get(changes[cell],0):changes[cell]=status
        for sheet,cells in pending.items():
            marks=self.marks.setdefault(sheet,{})
            for cell,status in cells.items():
                tips=list(dict.fromkeys(tooltips.get((sheet,cell),[])))
                if tips:self.pdf_tooltips.setdefault(sheet,{})[cell]='\n\n'.join(tips)
                else:self.pdf_tooltips.setdefault(sheet,{}).pop(cell,None)
                if status in ('difference','review'):marks[cell]=status
                elif (sheet,cell) in accepted_cells:
                    fill=self.sheet(sheet)['cells'].get(cell,{}).get('fill')
                    if fill in (COLORS['difference'][-6:],COLORS['review'][-6:]):fill=None
                    marks[cell]='restore:'+str(fill or '')
                else:marks.pop(cell,None)
        for key,block in blocks.items():
            marks=self.marks.setdefault(block['sheet'],{})
            for r in range(block['start'],block['end']+1):
                if marks.get(f'A{r}')=='verified':marks.pop(f'A{r}',None)
                if r in self.corrected_rows.get(block['sheet'],set()):marks[f'A{r}']='corrected'
                if block['matches']:marks[f'A{r}']='verified'
            if block['matches']:self.block_checks[key]=block
            else:self.block_checks.pop(key,None)
        self.mark_auto_cells()
        from review_notes import annotate
        if getattr(self,'suppress_notes_once',False):self.suppress_notes_once=False
        else:annotate(self,report)

    def mark_auto_cells(self):
        for sheet,cells in self.auto_cells.items():
            marks=self.marks.setdefault(sheet,{})
            for cell in cells:
                marks[cell]='auto_changed'
        for sheet,cells in self.manual_cells.items():
            for cell in cells:self.marks.setdefault(sheet,{})[cell]='manual_changed'

    def apply_plan(self,plan):
        for change in plan['changes']:
            self.validate(change['sheet'],change['cell'])
            current=self.cell(change['sheet'],change['cell'])
            if current['kind']!=change['before']['kind'] or current['value']!=change['before']['value']:
                raise ValueError('Предложение устарело: ячейка '+change['cell']+' изменилась. Повторите проверку.')
            typed(change['after'])
        touched=[]
        for change in plan['changes']:
            self.edit(change['sheet'],change['cell'],change['after'],keep_mark=False)
            touched.append((change['sheet'],openpyxl.utils.cell.coordinate_to_tuple(change['cell'])[0]))
        for sheet,row in touched:
            self.corrected_rows.setdefault(sheet,set()).add(row)
            self.marks.setdefault(sheet,{})[f'A{row}']='corrected'
        for change in plan['changes']:
            self.auto_cells.setdefault(change['sheet'],set()).add(change['cell'])
        self.mark_auto_cells()
