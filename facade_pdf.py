"""Text-layer reader for densely hatched facade schedules (avoids parsing drawing paths)."""
from contextlib import closing
import hashlib
import re
from pathlib import Path
import pypdfium2 as pdfium
from table_schema import schema_records


def read_facade(data,filename,pages=None,region=None):
    with pdfium.PdfDocument(data) as doc:
        selected=pages or list(range(1,len(doc)+1));sources=[]
        if any(n<1 or n>len(doc) for n in selected):raise ValueError('Номер страницы вне диапазона PDF')
        for n in selected:
            with closing(doc[n-1]) as page:
                with closing(page.get_textpage()) as textpage:
                    text=textpage.get_text_range().replace('\r','')
                    if 'Ведомость панелей фасадной сетки' not in text:return None
                    sources.append((n,text,page.get_size()))
        result={'schema_version':1,'filename':Path(filename).name,'sha256':hashlib.sha256(data).hexdigest(),
                'tables':[],'records':[],'pages':[],'warnings':[],'settings':{'reader':'facade-text'}}
        for n,text,(width,height) in sources:
            result['pages'].append({'number':n,'width':width,'height':height,'bbox':[0,0,width,height]})
            with closing(doc[n-1]) as page, closing(page.get_textpage()) as tp:
                def bounds(term):
                    search=tp.search(term);found=[]
                    while True:
                        hit=search.get_next()
                        if not hit:break
                        boxes=[tp.get_charbox(i) for i in range(hit[0],hit[0]+hit[1])]
                        found.append([min(b[0] for b in boxes),height-max(b[3] for b in boxes),max(b[2] for b in boxes),height-min(b[1] for b in boxes)])
                    search.close()
                    return max(found,key=lambda b:b[0]) if found else [0,0,width,height]
                normalize=lambda b:[b[0]/width,b[1]/height,b[2]/width,b[3]/height]
                title='Ведомость панелей фасадной сетки';body=text.split(title,1)[1]
                marks=list(re.finditer(r'(?m)^СФ-\d+\.\d+\s*$',body))
                rows=[['Марка','Описание','Площадь, м2','Кол-во, шт']];boxes=[bounds(title)];parts=[]
                for i,m in enumerate(marks):
                    chunk=body[m.end():marks[i+1].start() if i+1<len(marks) else len(body)]
                    components=[]
                    for part in re.split(r'(?m)^(?=СФГ?\s*$|АКП\s*$)',chunk):
                        values=re.search(r'(\d+)\s+(\d+[,.]\d+)\s*(?:$|\n)',part)
                        if not values:continue
                        components.append({'text':re.sub(r'\s+',' ',part[:values.start()]).strip(),'quantity':int(values[1]),'area':float(values[2].replace(',','.'))})
                    mark=m[0].strip();pos=bounds(mark)
                    following=bounds(marks[i+1][0].strip()) if i+1<len(marks) else None
                    box=[max(0,pos[0]-8),max(0,pos[1]-3),width,min(height,following[1]-2 if following and following[1]>pos[1] else pos[1]+75)]
                    if region and not (region[0]<=pos[0]/width<=region[2] and region[1]<=pos[1]/height<=region[3]):continue
                    rows.append([mark,'\n'.join(c['text'] for c in components),str(round(sum(c['area'] for c in components),6)) if components else '',str(sum(c['quantity'] for c in components)) if components else ''])
                    boxes.append(box);parts.append(components)
                if len(rows)>1:
                    info={'id':f'p{n}-facade','page':n,'title':title,'rows':rows,'row_boxes':boxes,'bbox':[min(b[0] for b in boxes),min(b[1] for b in boxes),width,max(b[3] for b in boxes)],'warnings':['Текстовый разбор плотного чертежа. Площадь конструкции — сумма площадей её панелей; проверьте исходник.']}
                    info['normalized_bbox']=normalize(info['bbox'])
                    records=schema_records(info,boxes,normalize)
                    for record,components in zip(records,parts):
                        record['facade_components']=components
                        record['warnings'].append('Текстовый разбор без проверки границ ячеек; требуется просмотр исходной таблицы')
                    result['tables'].append(info);result['records'].extend(records)
                title='Спецификация ходовых мостов'
                if title in text:
                    chunk=text.split(title,1)[1].split('Ведомость панелей',1)[0]
                    m=re.search(r'(М-\d+)\s+(.+?)\s+(\d+[,.]\d+)',chunk,re.S)
                    if m:
                        pos=bounds(m[1]);box=[max(0,pos[0]-8),max(0,pos[1]-50),min(width,pos[0]+500),min(height,pos[1]+30)]
                        if not region or region[0]<=pos[0]/width<=region[2] and region[1]<=pos[1]/height<=region[3]:
                            rows=[['Марка','Описание','Площадь, м2'],[m[1],re.sub(r'\s+',' ',m[2]),m[3]]]
                            info={'id':f'p{n}-walkway','page':n,'title':title,'rows':rows,'row_boxes':[box,box],'bbox':box,'normalized_bbox':normalize(box),'warnings':[]}
                            records=schema_records(info,[box,box],normalize)
                            for record in records:record['warnings'].append('Текстовый разбор без проверки границ ячеек; требуется просмотр исходной таблицы')
                            result['tables'].append(info);result['records'].extend(records)
        return result
