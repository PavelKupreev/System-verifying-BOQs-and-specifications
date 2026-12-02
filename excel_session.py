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
COLORS = {'difference': 'FFFFD9D9', 'review': 'FFFFF0BD', 'verified': 'FFC6EFCE', 'corrected': 'FFC6EFCE', 'auto_changed': 'FFBFE5FF'}


def section_ranges(sheet):
    """Find real heading rows; numbered subheadings remain inside their parent."""
    headings=[];table_started=False
    for r in range(1,sheet['rows']+1):
        a=str(sheet['cells'].get(f'A{r}',{}).get('value') or '').strip()
        b=str(sheet['cells'].get(f'B{r}',{}).get('value') or '').strip()
        if 'наименование работ' in b.lower():table_started=True;continue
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
        if include_marks:
            for sheet, cells in marks.items():
                for coordinate, status in cells.items():
                    if status in COLORS:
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
        self.groups=None
        self.block_checks={};self.corrected_rows={};self.auto_cells={}

    def meta(self):
        return {'name':self.name,'revision':self.revision,
                'changes':sum(len(c) for c in self.patches.values()),
                'sheets':[{k:v for k,v in s.items() if k!='cells'} for s in self.sheets]}

    def sheet(self,name):
        sheet=next((s for s in self.sheets if s['name']==name),None)
        if sheet is None:raise ValueError('Лист Excel не найден')
        return sheet

    def cell(self,sheet,coordinate):
        return self.patches.get(sheet,{}).get(coordinate,self.sheet(sheet)['cells'].get(coordinate,{'kind':'blank','value':None}))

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

    def edit(self,sheet,coordinate,patch,keep_mark=True):
        self.validate(sheet,coordinate)
        converted=typed(patch)
        before=self.cell(sheet,coordinate)
        original=self.sheet(sheet)['cells'].get(coordinate,{'kind':'blank','value':None})
        patch={k:patch[k] for k in ('kind','value')}
        if patch['kind'] in ('number','blank','boolean'):patch['value']=converted
        if patch['kind']==original['kind'] and patch['value']==original['value']:
            self.patches.setdefault(sheet,{}).pop(coordinate,None)
        else:self.patches.setdefault(sheet,{})[coordinate]=patch
        if not keep_mark:self.marks.setdefault(sheet,{}).pop(coordinate,None)
        self.auto_cells.setdefault(sheet,set()).discard(coordinate)
        if self.marks.get(sheet,{}).get(coordinate)=='auto_changed':self.marks[sheet].pop(coordinate,None)
        row=openpyxl.utils.cell.coordinate_to_tuple(coordinate)[0]
        for key,block in list(self.block_checks.items()):
            if block['sheet']==sheet and block['start']<=row<=block['end']:
                for r in range(block['start'],block['end']+1):
                    if self.marks.get(sheet,{}).get(f'A{r}')=='verified':self.marks[sheet].pop(f'A{r}',None)
                self.block_checks.pop(key,None)
        self.corrected_rows.setdefault(sheet,set()).discard(row)
        if self.marks.get(sheet,{}).get(f'A{row}')=='corrected':self.marks[sheet].pop(f'A{row}',None)
        self.revision+=1;self.groups=None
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
                              'edited':address in self.patches.get(name,{}),
                              'mark':self.marks.get(name,{}).get(address)})
            rows.append({'number':r,'cells':cells})
        return {'rows':rows,'start':start,'total':sheet['rows'],'name':name,
                'range_start':lo,'range_end':hi,'count':count,'section':selected,'whole_section':whole_section,
                'columns':[openpyxl.utils.get_column_letter(c) for c in range(1,sheet['columns']+1)],
                'merged':sheet['merged'],'meta':self.meta()}

    def annotate(self,report):
        pending={}
        blocks={}
        for item in report['items']:
            if not item['group']:continue
            sheet=item['group']['sheet'];changes=pending.setdefault(sheet,{})
            group=item['group'];start=group['header_row'];end=max([start]+[w['row'] for w in group['works']])
            key=(sheet,start)
            block=blocks.setdefault(key,{'sheet':sheet,'start':start,'end':end,'matches':True})
            block['matches']=block['matches'] and item['status']=='match'
            entries=[(q['cell'],q['status']) for q in item['quantities']]
            entries += [(c['excel']['text_cell'],c['status']) for c in item['composition'] if c.get('excel')]
            for cell,status in entries:
                rank={'match':0,'excluded':0,'review':1,'difference':2}
                if cell not in changes or rank.get(status,0)>rank.get(changes[cell],0):changes[cell]=status
        for sheet,cells in pending.items():
            marks=self.marks.setdefault(sheet,{})
            for cell,status in cells.items():
                if status in ('difference','review'):marks[cell]=status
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

    def mark_auto_cells(self):
        for sheet,cells in self.auto_cells.items():
            marks=self.marks.setdefault(sheet,{})
            for cell in cells:
                marks[cell]='auto_changed'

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
