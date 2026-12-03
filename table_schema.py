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
        (r'ходов.*мост','Ходовые мосты'),
        (r'фонар','Зенитные фонари'),(r'козыр','Стеклянные козырьки'),
        (r'жалюз','Жалюзийные панели'),(r'фасад','Фасадные панели'),
        (r'кровельн.*лотк|лотк.*кровель','Наружные кровельные лотки'),
        (r'вертикальн.*лестниц','Вертикальные лестницы'),(r'металлическ.*лестниц','Металлические лестницы'),
        (r'отлив','Отливы'),(r'ворон','Воронки'),(r'водосточн.*труб','Водосточные трубы'),
        (r'наруж.*потол','Наружные потолки'),
        (r'стен.*наруж','Стены наружные'),(r'стен.*внутр|^перегородки$','Стены внутренние'),
        (r'стен и перегород','Стены и перегородки'),
        (r'утеплен.*внутр','Утепление внутреннее'),(r'утеплен.*наруж','Утепление наружное'),
        (r'утеплител','Утеплитель'),(r'раздвижн.*перегород','Раздвижные перегородки'),
        (r'сантехническ.*перегород','Сантехнические перегородки'),
        (r'огражден','Ограждения'),(r'перемыч','Перемычки'),
        (r'вентиляцион.*решет','Вентиляционные решетки'),(r'ворот','Ворота'),
        (r'оконн.*проем','Окна'),(r'люк','Люки'),(r'двер','Двери'),
        (r'шумоизоляц.*шв|звукоизоляц.*шв','Шумоизоляционные швы'),
        (r'грязезащит.*решет','Грязезащитные решетки'),
        (r'решет.*приям','Решетки приямков'),(r'решет.*лотк','Решетки лотков'),
        (r'витраж.*внутр|внутр.*витраж','Внутренние витражи'),
        (r'лотк','Лотки автостоянки'),(r'витраж.*наруж|наруж.*витраж|заполнени.*витраж','Наружные витражи'),
        (r'отделк.*потол','Потолки'),(r'отделк.*стен','Стены'),
        (r'лестниц','Лестницы'),(r'пол[ыа](?:\b|м)','Полы'),(r'кров[ел]*л','Кровли')]:
        if re.search(pattern,v):return label
    return re.sub(r'^(спецификация|ведомость|экспликация)\s*','',v).strip('. ')


def layout(rows):
    """Recognize columns by meaning, independently of the table's title."""
    for index,row in enumerate(rows[:8]):
        headers=[key(v) for v in row]
        name=next((i for i,v in enumerate(headers) if v=='тип отделки'),None)
        if name is None:name=next((i for i,v in enumerate(headers) if v.startswith('наименование')),None)
        if name is None:name=next((i for i,v in enumerate(headers) if v=='описание' or v.startswith('данные элементов')),None)
        if name is None and 'обозначение' in headers and 'примечание' in headers:name=headers.index('примечание')
        measures={}
        for i,v in enumerate(headers):
            if 'по этажам' in v:continue
            if 'площадь' in v:measures[i]=('Площадь','м2')
            elif 'длина' in v:measures[i]=('Длина / количество','mixed' if 'шт' in v else 'м')
            elif re.search(r'кол\s*-?\s*во|количество|^кол[.,]',v):measures[i]=('Количество','шт')
            elif 'объем' in v:measures[i]=('Объём','м3' if 'м3' in v else '')
        if name is None or not measures:continue
        return {'header':index,'name':name,'mark':next((i for i,v in enumerate(headers) if v in ('марка','поз.','поз','позиция','тип')),None),
                'note':next((i for i,v in enumerate(headers) if ('примечан' in v or v=='описание') and i!=name),None),
                'designation':next((i for i,v in enumerate(headers) if v=='обозначение'),None),
                'unit':next((i for i,v in enumerate(headers) if v.startswith('ед.')),None),
                'attributes':{i:v for i,v in enumerate(headers) if v.startswith(('ширина','высота','вхшхг'))},
                'floor_counts':next((i for i,v in enumerate(headers) if 'по этажам' in v),None),
                'measures':measures,'layers':'тип отделки' in headers or any(v.startswith('данные элементов') for v in headers)}
    return None


MARK_PATTERN=r'[А-Яа-яA-Za-z]{1,8}[-–—]?\d+(?:\.\d+)*(?:\*+)?(?:-[а-яА-Яa-zA-Z]+)?(?:\*+)?'


def row_mark(value,direction_name=''):
    if direction_name=='Двери':
        m=re.match(r'^\s*(\d+(?:\.\d+)*[А-Яа-я]*\**)(?=\s)',str(value));
        if m:return m[1]
    if direction_name in ('Воронки','Водосточные трубы'):
        m=re.search(r'\b(ВВп|ВВ|ВТ)\b',str(value),re.I)
        if m:return m[1]
    found=re.search(r'(?<![\w-])('+MARK_PATTERN+r')(?![\w*-]|\.\d)',text(value))
    if not found:return ''
    if re.match(r'\s*(?:,|[-–—]\s*[А-ЯA-Z]+[-–—]?\d)',text(value)[found.end():]):return ''
    return found[1]


def assembly_header(value):
    m=re.match(r'^\s*('+MARK_PATTERN+r')\s*\(?(\d+(?:[.,]\d+)?)\s*[хx×]\s*(\d+(?:[.,]\d+)?).*?\)\s*[-–—]\s*(\d+)\s*шт',text(value),re.I)
    if not m:return None
    return {'mark':m[1],'width':float(m[2].replace(',','.')),'height':float(m[3].replace(',','.')),'count':int(m[4])}


def schema_records(info, boxes, normalizer, context=None):
    """Convert product/finish tables; continuation context is limited to one page/direction."""
    from extractor import number, split_elements
    rows=info['rows']; spec=info.get('schema_override') or layout(rows)
    if not spec:return []
    direction_name=info.get('direction_override') or direction(info['title']); records=[]
    context=context if context is not None else {}
    base_direction=direction_name
    if direction_name in ('Стены и перегородки','Утеплитель','Двери'):
        direction_name=context.get('section:'+base_direction,direction_name)
    if 'витраж' in direction_name.lower():
        first_parent=next((assembly_header(text(v)) for row in rows for v in row if assembly_header(text(v))),None)
        if first_parent:direction_name='Внутренние витражи' if mark_key(first_parent['mark']).startswith('вв') else 'Наружные витражи'
    assembly=context.get(direction_name) if 'витраж' in direction_name.lower() else None
    skipped=[]
    for index,row in enumerate(rows[spec['header']+1:],spec['header']+1):
        def val(col):return text(row[col]) if col is not None and col<len(row) else ''
        mark=val(spec['mark']); name=val(spec['name']); note=val(spec['note'])
        if not name and mark and base_direction in ('Стены и перегородки','Утеплитель','Двери'):
            heading=re.sub(r'^\d+[.)]\s*','',mark)
            detected=direction(heading)
            if detected in ('Стены наружные','Стены внутренние','Утепление внутреннее','Утепление наружное','Двери','Люки'):
                direction_name=detected;context['section:'+base_direction]=detected;continue
        measure=[{'label':label,'unit':val(spec['unit']) or unit,'value':number(val(col)),'raw':val(col)} for col,(label,unit) in spec['measures'].items()]
        parent=assembly_header(mark)
        if parent and not name:
            bbox=boxes[index] or list(info['bbox'])
            assembly={'id':f"{info['id']}-r{index+1}",'table_id':info['id'],'page':info['page'],
                'record_kind':'assembly','direction':direction_name,'section':'','type':parent['mark'],'name':mark,
                'composition':'','elements':[],'area':parent['width']*parent['height']*parent['count']/1e6,
                'area_raw':str(parent['width']*parent['height']*parent['count']/1e6),'unit':'м2','note':'',
                'bbox':bbox,'normalized_bbox':normalizer(bbox),'warnings':[] if boxes[index] else ['Границы заголовка конструкции требуют просмотра'],'reviewed':False,'assembly':parent,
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
            if m['unit']=='mixed':
                m['unit']='шт' if re.search(r'шт\.?$',m['raw'],re.I) else 'м'
                m['value']=number(re.sub(r'\s*(шт\.?|м\.?п\.?|м)\s*$','',m['raw'],flags=re.I))
            if re.match(r'^0\s+\d',m['raw']):warnings.append(m['label']+': возможен текст из соседней ячейки')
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
        is_layers=spec['layers'] or direction_name in ('Стены наружные','Стены внутренние','Наружные потолки')
        composition=(row[spec['name']] or '')+('\n'+note if note and not is_layers else '')
        attributes={label:val(col) for col,label in spec.get('attributes',{}).items() if val(col)}
        if not is_layers and attributes:composition+='\n'+'; '.join(label+': '+value for label,value in attributes.items())
        elements,issues=split_elements(composition) if is_layers else ([{'number':1,'text':text(composition)}],[])
        if not elements and is_layers:
            elements=[{'number':1,'text':text(composition)}]
        # Finishing descriptions deliberately have a system/substrate heading before item 1.
        issues=[w for w in issues if w!='Перед первым элементом есть неразобранный текст']
        warnings.extend(issues)
        floor_quantities=[]
        if spec.get('floor_counts') is not None:
            start=spec['floor_counts'];end=min(spec['measures']);subheaders=rows[spec['header']+1]
            floor_quantities=[{'floor':text(subheaders[c]),'raw':val(c),'value':number(val(c))} for c in range(start,end)]
            if any(q['value'] is None for q in floor_quantities):warnings.append('Не все количества по этажам распознаны; сравнивается только итоговая колонка')
            elif primary['value'] is not None and abs(sum(q['value'] for q in floor_quantities)-primary['value'])>1e-9:
                warnings.append('Сумма количеств по этажам не равна итоговой колонке PDF')
        records.append({'id':f"{info['id']}-r{index+1}",'table_id':info['id'],'page':info['page'],
            'record_kind':'layers' if is_layers else 'product','direction':direction_name,'section':'',
            'type':mark or name,'has_mark':bool(mark),'name':name,'composition':composition,'elements':elements,
            'area':primary['value'],'area_raw':primary['raw'],'unit':primary['unit'],'measurements':measure,
            'note':note,'designation':val(spec['designation']),'attributes':attributes,'floor_quantities':floor_quantities,'bbox':bbox,'normalized_bbox':normalizer(bbox),
            'warnings':warnings,'reviewed':False})
    info['kind']='structured';info['schema']=spec
    if skipped:info['warnings'].append('Не разобраны строки: '+', '.join(map(str,skipped)))
    return records


def link_diagrams(result,page,normalizer):
    """Cross-check the quantity printed next to a lintel sketch, without interpreting drawing text."""
    for table in result['tables']:
        if table['page']!=page or table['kind']!='raw' or 'перемыч' not in key(table['title']):continue
        if not any('схема сечения' in key(v) for row in table['rows'][:3] for v in row):continue
        linked=[];missing=[]
        for i,row in enumerate(table['rows']):
            if len(row)<2:continue
            mark=text(row[0]);m=re.fullmatch(r'\((\d+)\s*шт\.?\)',text(row[1]),re.I)
            if not m:continue
            matches=[r for r in result['records'] if r['page']==page and r['direction']=='Перемычки' and mark_key(r['type'])==mark_key(mark)]
            if len(matches)!=1:missing.append(mark);continue
            record=matches[0];quantity=int(m[1]);linked.append(mark)
            if record['area']!=quantity:record['warnings'].append(f'Схема {mark}: {quantity} шт., в спецификации {record["area"]}; проверьте расхождение внутри PDF')
            bbox=table['row_boxes'][i] or table['bbox']
            record.setdefault('source_parts',[]).append({'table_id':table['id'],'bbox':bbox,'normalized_bbox':normalizer(bbox)})
            record.setdefault('drawing_checks',[]).append({'table_id':table['id'],'mark':mark,'quantity':quantity,'matches':record['area']==quantity})
        if linked:
            table['kind']='reference';table['warnings']=['Количество возле схем сопоставлено со спецификацией. Геометрия и армирование чертежей автоматически не проверяются.']
            if missing:table['warnings'].append('Не сопоставлены схемы: '+', '.join(missing))
