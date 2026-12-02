"""Header-driven table schemas shared by extraction and comparison."""
import re


def text(value):
    return re.sub(r'\s+', ' ', str(value or '')).strip()


def key(value):
    return text(value).lower().replace('ё', 'е').replace('²', '2').replace('³', '3')


def mark_key(value):
    # Preserve dots, suffixes and stars: РП-1 is NOT РП-1.1.
    return re.sub(r'\s+', '', key(value)).translate(str.maketrans({'–':'-', '—':'-'}))


def unit_key(value):
    v=re.sub(r'[\s.]', '', key(value)).replace('^','')
    return {'мп':'м','пм':'м','погм':'м','шт':'шт','м2':'м2','м3':'м3','кг':'кг','т':'т','м':'м'}.get(v,v)


def direction(value):
    v=key(value)
    for pattern,label in [
        (r'шумоизоляц.*шв|звукоизоляц.*шв','Шумоизоляционные швы'),
        (r'грязезащит.*решет','Грязезащитные решетки'),
        (r'решет.*приям','Решетки приямков'),(r'решет.*лотк','Решетки лотков'),
        (r'лотк','Лотки автостоянки'),(r'витраж.*наруж|наруж.*витраж|заполнени.*витраж','Наружные витражи'),
        (r'витраж.*внутр|внутр.*витраж','Внутренние витражи'),
        (r'отделк.*потол','Потолки'),(r'отделк.*стен','Стены'),
        (r'лестниц','Лестницы'),(r'пол[ыа](?:\b|м)','Полы'),(r'кровл','Кровли')]:
        if re.search(pattern,v):return label
    return re.sub(r'^(спецификация|ведомость|экспликация)\s*','',v).strip('. ')


def layout(rows):
    """Recognize columns by meaning, independently of the table's title."""
    for index,row in enumerate(rows[:8]):
        headers=[key(v) for v in row]
        name=next((i for i,v in enumerate(headers) if v=='тип отделки'),None)
        if name is None:name=next((i for i,v in enumerate(headers) if v.startswith('наименование')),None)
        measures={}
        for i,v in enumerate(headers):
            if 'площадь' in v:measures[i]=('Площадь','м2')
            elif 'длина' in v:measures[i]=('Длина','м')
            elif re.search(r'кол\s*-?\s*во|количество',v):measures[i]=('Количество','шт' if 'шт' in v else '')
            elif 'объем' in v:measures[i]=('Объём','м3' if 'м3' in v else '')
        if name is None or not measures:continue
        return {'header':index,'name':name,'mark':next((i for i,v in enumerate(headers) if v in ('марка','поз.','поз','позиция','тип')),None),
                'note':next((i for i,v in enumerate(headers) if 'примечан' in v),None),
                'designation':next((i for i,v in enumerate(headers) if v=='обозначение'),None),
                'unit':next((i for i,v in enumerate(headers) if v.startswith('ед.')),None),
                'measures':measures,'layers':'тип отделки' in headers}
    return None


MARK_PATTERN=r'[А-Яа-яA-Za-z]{1,8}[-–—]?\d+(?:\.\d+)*(?:\*+)?(?:-[а-яА-Яa-zA-Z]+)?(?:\*+)?'


def row_mark(value):
    found=re.search(r'(?<![\w-])('+MARK_PATTERN+r')(?![\w*-]|\.\d)',text(value))
    if not found:return ''
    if re.match(r'\s*(?:,|[-–—]\s*[А-ЯA-Z]+\d)',text(value)[found.end():]):return ''
    return found[1]


def assembly_header(value):
    m=re.match(r'^\s*('+MARK_PATTERN+r')\s*\((\d+(?:[.,]\d+)?)\s*[хx×]\s*(\d+(?:[.,]\d+)?).*?\)\s*[-–—]\s*(\d+)\s*шт',text(value),re.I)
    if not m:return None
    return {'mark':m[1],'width':float(m[2].replace(',','.')),'height':float(m[3].replace(',','.')),'count':int(m[4])}


def schema_records(info, boxes, normalizer, context=None):
    """Convert product/finish tables; continuation context is limited to one page/direction."""
    from extractor import number, split_elements
    rows=info['rows']; spec=info.get('schema_override') or layout(rows)
    if not spec:return []
    direction_name=info.get('direction_override') or direction(info['title']); records=[]
    context=context if context is not None else {}
    assembly=context.get(direction_name) if 'витраж' in direction_name.lower() else None
    skipped=[]
    for index,row in enumerate(rows[spec['header']+1:],spec['header']+1):
        def val(col):return text(row[col]) if col is not None and col<len(row) else ''
        mark=val(spec['mark']); name=val(spec['name']); note=val(spec['note'])
        measure=[{'label':label,'unit':val(spec['unit']) or unit,'value':number(val(col)),'raw':val(col)} for col,(label,unit) in spec['measures'].items()]
        parent=assembly_header(mark)
        if parent and not name:
            bbox=boxes[index]
            assembly={'id':f"{info['id']}-r{index+1}",'table_id':info['id'],'page':info['page'],
                'record_kind':'assembly','direction':direction_name,'section':'','type':parent['mark'],'name':mark,
                'composition':'','elements':[],'area':parent['width']*parent['height']*parent['count']/1e6,
                'area_raw':str(parent['width']*parent['height']*parent['count']/1e6),'unit':'м2','note':'',
                'bbox':bbox,'normalized_bbox':normalizer(bbox),'warnings':[],'reviewed':False,'assembly':parent,
                'source_parts':[]}
            records.append(assembly);context[direction_name]=assembly;continue
        if not name:
            # Section headings are allowed; rows with a quantity but no description are not.
            if any(m['raw'] for m in measure):skipped.append(index+1)
            continue
        if not any(m['raw'] for m in measure) and spec['mark'] is not None and not re.fullmatch(r'[\w.*–—-]+',mark):
            skipped.append(index+1)
            continue
        warnings=[]
        for m in measure:
            if m['value'] is None:warnings.append(m['label']+': значение не распознано как одно число')
            if not m['unit']:warnings.append(m['label']+': единица измерения не определена')
        bbox=boxes[index]
        if bbox is None:
            bbox=info['bbox'];warnings.append('Границы строки не определены')
        if assembly is not None and 'витраж' in direction_name.lower():
            element={'number':len(assembly['elements'])+1,'mark':mark,'text':name+(' '+note if note else ''),
                     'quantity':measure[0]['value'],'unit':measure[0]['unit'],'designation':val(spec['designation']),
                     'table_id':info['id'],'bbox':bbox,'normalized_bbox':normalizer(bbox)}
            assembly['elements'].append(element);assembly['warnings'].extend(warnings)
            assembly['composition']+='\n'+str(element['number'])+'. '+mark+' '+element['text']+'; количество: '+measure[0]['raw']+' '+measure[0]['unit']
            assembly['source_parts'].append({'table_id':info['id'],'bbox':bbox,'normalized_bbox':normalizer(bbox)})
            if info['id']==assembly['table_id']:
                assembly['bbox'][3]=max(assembly['bbox'][3],bbox[3]);assembly['normalized_bbox']=normalizer(assembly['bbox'])
            continue
        if 'витраж' in direction_name.lower():warnings.append('Не определена родительская конструкция витража; выберите все колонки таблицы')
        primary=next((m for m in measure if unit_key(m['unit'])=='м2'),measure[0])
        composition=(row[spec['name']] or '')+('\n'+note if note and not spec['layers'] else '')
        elements,issues=split_elements(composition) if spec['layers'] else ([{'number':1,'text':text(composition)}],[])
        # Finishing descriptions deliberately have a system/substrate heading before item 1.
        issues=[w for w in issues if w!='Перед первым элементом есть неразобранный текст']
        warnings.extend(issues)
        records.append({'id':f"{info['id']}-r{index+1}",'table_id':info['id'],'page':info['page'],
            'record_kind':'layers' if spec['layers'] else 'product','direction':direction_name,'section':'',
            'type':mark or name,'has_mark':bool(mark),'name':name,'composition':composition,'elements':elements,
            'area':primary['value'],'area_raw':primary['raw'],'unit':primary['unit'],'measurements':measure,
            'note':note,'designation':val(spec['designation']),'bbox':bbox,'normalized_bbox':normalizer(bbox),
            'warnings':warnings,'reviewed':False})
    info['kind']='structured';info['schema']=spec
    if skipped:info['warnings'].append('Не разобраны строки: '+', '.join(map(str,skipped)))
    return records
