"""Read-only PDF table extraction. Coordinates are PDF points, top-origin."""
from __future__ import annotations

import argparse
import csv
import hashlib
import io
import json
import re
import zipfile
from pathlib import Path

import pdfplumber
from table_schema import layout, schema_records

SETTINGS = {"snap_tolerance": 1, "join_tolerance": 2}


def page_count(data):
    with pdfplumber.open(io.BytesIO(data)) as document:
        return len(document.pages)


def compact(value):
    return re.sub(r"\s+", " ", value or "").strip()


def number(value):
    value = re.sub(r"[\s\u00a0]", "", value or "").replace(",", ".")
    return float(value) if re.fullmatch(r"\d+(?:\.\d+)?", value) else None


def split_elements(text):
    matches = list(re.finditer(r"(?m)^\s*(\d{1,2})[.)]\s*(?=[^\d\s])", text or ""))
    elements = []
    for i, match in enumerate(matches):
        end = matches[i + 1].start() if i + 1 < len(matches) else len(text)
        raw = text[match.end():end].strip()
        elements.append({"number": int(match[1]), "text": compact(raw), "raw_text": raw})
    warnings = []
    if not elements:
        warnings.append("Не удалось выделить нумерованные элементы")
    elif [e["number"] for e in elements] != list(range(1, len(elements) + 1)):
        warnings.append("Нарушена последовательность номеров элементов")
    if matches and text[:matches[0].start()].strip():
        warnings.append("Перед первым элементом есть неразобранный текст")
    return elements, warnings


def normalize_bbox(bbox, page):
    x, y, _, _ = page.bbox
    return [(bbox[0]-x)/page.width, (bbox[1]-y)/page.height,
            (bbox[2]-x)/page.width, (bbox[3]-y)/page.height]


def extract_pdf(data: bytes, filename="document.pdf", page_numbers=None, region=None):
    from facade_pdf import read_facade
    facade=read_facade(data,filename,page_numbers,region)
    if facade is not None:return facade
    result = {"schema_version": 1, "filename": Path(filename).name,
              "sha256": hashlib.sha256(data).hexdigest(), "tables": [], "records": [],
              "pages": [], "warnings": [], "settings": SETTINGS}
    with pdfplumber.open(io.BytesIO(data)) as document:
        selected = page_numbers or list(range(1, len(document.pages)+1))
        if any(n < 1 or n > len(document.pages) for n in selected):
            raise ValueError("Номер страницы вне диапазона PDF")
        section = ""
        for n in selected:
            page = document.pages[n-1]
            result["pages"].append({"number": n, "width": page.width,
                                    "height": page.height, "bbox": list(page.bbox)})
            if not page.chars:
                result["warnings"].append(f"Страница {n}: нет текстового слоя. Требуется OCR; в этой версии он не подключён.")
                continue
            working = page
            if region:
                if len(region) != 4 or not (0 <= region[0] < region[2] <= 1 and 0 <= region[1] < region[3] <= 1):
                    raise ValueError("Некорректная область страницы")
                x,y,_,_ = page.bbox
                working = page.crop((x+region[0]*page.width,y+region[1]*page.height,
                                     x+region[2]*page.width,y+region[3]*page.height))
            found = working.find_tables(SETTINGS)
            # Reading order: columns on this landscape sheet have a shared top.
            found.sort(key=lambda t: (round(t.bbox[1]/10), t.bbox[0]))
            extracted = [(t, t.extract(x_tolerance=2, y_tolerance=3)) for t in found]
            # The sheet border can join distant specification columns into one grid.
            # Re-extract each repeated header within its own horizontal bounds.
            expanded=[]
            for t,rows in extracted:
                split=False
                for ri,row in enumerate(rows[:8]):
                    if not any('витраж' in compact(v).lower() for r in rows[:2] for v in r if v):break
                    starts=[i for i,v in enumerate(row) if compact(v)=='Марка']
                    if len(starts)<2:continue
                    for start in starts:
                        end=next((j for j in range(start+1,len(row)) if compact(row[j]) in ('Описание','Примечание')),None)
                        if end is None:continue
                        cells=[c for c in t.rows[ri].cells[start:end+1] if c]
                        left=min(c[0] for c in cells);right=max(c[2] for c in cells);top=min(c[1] for c in cells)
                        crop=working.crop((left,max(working.bbox[1],top-25),right,working.bbox[3]))
                        parts=[(p,p.extract(x_tolerance=2,y_tolerance=3)) for p in crop.find_tables(SETTINGS)]
                        parts=[p for p in parts if layout(p[1])]
                        if parts:expanded.extend(parts);split=True
                    if split:break
                if not split:expanded.append((t,rows))
            extracted=expanded
            def order(pair):
                t,rows=pair; schema=layout(rows)
                cells=[c for c in t.rows[schema['header']].cells if c] if schema else []
                if any('витраж' in compact(v).lower() for row in rows[:2] for v in row if v):
                    markcell=t.rows[schema['header']].cells[schema['mark']] if schema and schema['mark'] is not None else None
                    return (-1,markcell[0] if markcell else t.bbox[0])
                return (round((cells[0][1] if cells else t.bbox[1])/50),min(c[0] for c in cells) if cells else t.bbox[0])
            extracted.sort(key=order)
            context={}
            recognized_boxes = [t.bbox for t, rows in extracted if rows and
                                re.search(r"экспликация|ведомость|спецификация|перечень",
                                          compact(" ".join(v or "" for v in rows[0])), re.I)]
            for table, raw in extracted:
                title = compact(" ".join(v or "" for v in raw[0])) if raw else ""
                titles=[compact(v) for v in raw[0] if v and re.search(r'экспликация|ведомость|спецификация|перечень',v,re.I) and len(v)<250]
                if titles:title=re.sub(r'^\d+\s+','',min(titles,key=len))
                known = re.search(r"экспликация|ведомость|спецификация|перечень", title, re.I)
                if not known and layout(raw):
                    schema=layout(raw)
                    cells=[c for c in table.rows[schema['header']].cells if c]
                    top=min(c[1] for c in cells)
                    if top>page.bbox[1]:
                        above=page.crop((min(c[0] for c in cells),max(page.bbox[1],top-45),max(c[2] for c in cells),top)).extract_text() or ''
                        heading=next((line for line in above.splitlines() if re.search(r'экспликация|ведомость|спецификация|перечень',line,re.I)),None)
                        if heading:title=compact(heading);known=True
                if not known and not layout(raw) and not region:
                    continue  # drawing grids and title block
                if not known and not layout(raw) and any(b[0]-2 <= table.bbox[0] and b[1]-2 <= table.bbox[1]
                                     and b[2]+2 >= table.bbox[2] and b[3]+2 >= table.bbox[3]
                                     for b in recognized_boxes):
                    continue  # stair/floor diagrams inside a recognized parent table
                if len(raw) < 2:
                    continue
                tid = f"p{n}-t{len(result['tables'])+1}"
                header_index = next((i for i,r in enumerate(raw[:5]) if any(compact(v)=="Тип" for v in r)
                                     and any("Данные элементов" in (v or "") for v in r)), None)
                info = {"id": tid, "page": n, "title": title or "Таблица из выделенной области",
                        "bbox": list(table.bbox), "normalized_bbox": normalize_bbox(table.bbox,page),
                        "rows": raw, "kind": "raw", "warnings": []}
                info['row_boxes']=[[min(c[0] for c in row.cells if c),min(c[1] for c in row.cells if c),
                                    max(c[2] for c in row.cells if c),max(c[3] for c in row.cells if c)] for row in table.rows]
                result["tables"].append(info)
                if header_index is None:
                    schema=layout(raw)
                    if schema:
                        columns=[schema[k] for k in ('mark','name','note','designation','unit') if schema[k] is not None]+list(schema['measures'])
                        headers=[table.rows[schema['header']].cells[c] for c in columns if table.rows[schema['header']].cells[c]]
                        left=min(c[0] for c in headers);right=max(c[2] for c in headers)
                        boxes=[]
                        for row in table.rows:
                            cells=[row.cells[c] for c in columns if c<len(row.cells) and row.cells[c] and row.cells[c][0]>=left-2 and row.cells[c][2]<=right+2]
                            boxes.append([left,min(c[1] for c in cells),right,max(c[3] for c in cells)] if cells else None)
                        records=schema_records(info,boxes,lambda b:normalize_bbox(b,page),context)
                        result['records'].extend(records)
                        used=[b for b in boxes[schema['header']:] if b]
                        if used:
                            info['bbox']=[left,headers[0][1]-20,right,max(b[3] for b in used)]
                            info['normalized_bbox']=normalize_bbox(info['bbox'],page)
                        if not records and not context:info['warnings'].append('Строки для проверки не распознаны')
                    else:
                        info["warnings"].append("Не проверено: структура таблицы пока не сопоставлена с ВОР. Исходная сетка сохранена; таблица будет показана в отчёте охвата.")
                    continue
                info["kind"] = "elements"
                header = raw[header_index]
                cols = {"type": next(i for i,v in enumerate(header) if compact(v)=="Тип"),
                        "name": next(i for i,v in enumerate(header) if compact(v)=="Наименование"),
                        "composition": next(i for i,v in enumerate(header) if "Данные элементов" in (v or "")),
                        "area": next(i for i,v in enumerate(header) if "Площадь" in (v or ""))}
                note_col = next((i for i,v in enumerate(header) if "Примечание" in (v or "")), None)
                # The first table is joined to the drawing frame. Use actual header columns.
                header_cells = [c for c in table.rows[header_index].cells[cols["type"]:] if c]
                body_bounds = []
                direction = "Лестницы" if "лестниц" in title.lower() else "Полы"
                for index in range(header_index+1, len(raw)):
                    row = raw[index]
                    mark = compact(row[cols["type"]])
                    if re.match(r"^\d+\.\s*Полы", mark, re.I):
                        section = mark
                        body_bounds.append(table.rows[index].cells[cols["type"]])
                        continue
                    if not re.fullmatch(r"\d+(?:\.\d+)*", mark):
                        continue
                    cell = table.rows[index].cells[cols["type"]]
                    if not cell:
                        continue
                    body_bounds.append(cell)
                    text = row[cols["composition"]] or ""
                    elements, warnings = split_elements(text)
                    area_raw = row[cols["area"]] or ""
                    area = number(area_raw)
                    if area is None:
                        warnings.append("Площадь не распознана как одно число")
                    if not compact(row[cols["name"]]):
                        warnings.append("Название отсутствует или находится в объединённой ячейке")
                    bbox = [header_cells[0][0],cell[1],header_cells[-1][2],cell[3]]
                    record = {"id": f"{tid}-r{index+1}", "table_id": tid,"page": n,
                              "direction": direction, "section": section if direction=="Полы" else "",
                              "type": mark, "name": compact(row[cols["name"]]),
                              "composition": text, "elements": elements, "area": area,
                              "area_raw": area_raw, "unit": "м²",
                              "note": compact(row[note_col]) if note_col is not None else "",
                              "bbox": bbox,"normalized_bbox": normalize_bbox(bbox,page),
                              "warnings": warnings, "reviewed": False}
                    result["records"].append(record)
                if body_bounds:
                    bbox = [header_cells[0][0],table.bbox[1],header_cells[-1][2],max(c[3] for c in body_bounds)]
                    info["bbox"] = bbox
                    info["normalized_bbox"] = normalize_bbox(bbox,page)
            from table_schema import link_diagrams
            link_diagrams(result,n,lambda b:normalize_bbox(b,page))
            if not any(t["page"]==n for t in result["tables"]):
                result["warnings"].append(f"Страница {n}: подходящие таблицы не найдены. Попробуйте выделить область вручную.")
    return result


def extract_regions(data, filename, page_number, regions):
    """Extract independent zones, keeping unique table IDs and source coordinates."""
    if not isinstance(regions, list) or not 1 <= len(regions) <= 30:
        raise ValueError("Выберите от 1 до 30 зон")
    merged = None
    for index, region in enumerate(regions, 1):
        if not isinstance(region, list) or len(region) != 4:
            raise ValueError("Каждая зона должна содержать четыре координаты")
        part = extract_pdf(data, filename, [page_number], region)
        records_by_table = {}
        for record in part["records"]:
            records_by_table.setdefault(record["table_id"], []).append(record)
        if merged is None:
            merged = {**part, "tables": [], "records": [], "warnings": [], "regions": regions}
        merged["warnings"].extend(f"Зона {index}: {w}" for w in part["warnings"])
        remap={};new_records=[]
        for table in part["tables"]:
            duplicate = next((t for t in merged["tables"]
                              if all(abs(a-b) < 2 for a,b in zip(t["bbox"], table["bbox"]))), None)
            if duplicate:
                remap[table['id']]=duplicate['id']
                duplicate["zones"].append(index)
                continue
            old_id = table["id"]
            table["id"] = f"p{page_number}-t{len(merged['tables'])+1}"
            remap[old_id]=table['id']
            table["zones"] = [index]
            merged["tables"].append(table)
            for record in records_by_table.get(old_id, []):
                record["id"] = table["id"] + record["id"][len(old_id):]
                record["table_id"] = table["id"]
                merged["records"].append(record)
                new_records.append(record)
        for record in new_records:
            for entry in record.get('source_parts',[])+record.get('elements',[]):
                if entry.get('table_id') in remap:entry['table_id']=remap[entry['table_id']]
    return merged


def image_bytes(data, page_number, normalized=None, max_width=2600):
    with pdfplumber.open(io.BytesIO(data)) as doc:
        page = doc.pages[page_number-1]
        if normalized:
            x,y,_,_=page.bbox
            a,b,c,d=normalized
            page=page.crop((x+a*page.width,y+b*page.height,x+c*page.width,y+d*page.height))
        resolution = min(130, max_width*72/page.width)
        image = page.to_image(resolution=resolution)
        buffer=io.BytesIO()
        image.save(buffer,format="PNG")
        return buffer.getvalue()


def csv_bytes(rows):
    buffer=io.StringIO(newline="")
    writer=csv.writer(buffer,delimiter=";")
    for row in rows:
        # Avoid spreadsheet formula execution when opening arbitrary extracted text.
        writer.writerow([("'"+v if v.lstrip().startswith(("=","+","-","@")) else v)
                         if isinstance(v,str) else v for v in row])
    return buffer.getvalue().encode("utf-8-sig")


def export_zip(result, data=None):
    buffer=io.BytesIO()
    with zipfile.ZipFile(buffer,"w",zipfile.ZIP_DEFLATED) as z:
        z.writestr("data.json",json.dumps(result,ensure_ascii=False,indent=2))
        rows=[["Раздел","Подраздел","Тип / марка","Наименование","Объём","Ед.","Состав (исходный текст)","Примечание","Страница","Таблица","Замечания","Проверено"]]
        elements=[["Раздел","Подраздел","Тип","Номер элемента","Элемент","Объём позиции","Ед.","Страница","ID строки","Марка элемента","Количество элемента","Ед. элемента"]]
        measurements=[['Раздел','Тип / марка','Показатель','Значение','Ед.','ID строки']]
        for r in result["records"]:
            rows.append([r["direction"],r["section"],r["type"],r["name"],r["area_raw"],r["unit"],r["composition"],r["note"],r["page"],r["table_id"],"; ".join(r["warnings"]),"Да" if r.get("reviewed") else "Нет"])
            for e in r["elements"]:
                elements.append([r["direction"],r["section"],r["type"],e["number"],e["text"],r["area_raw"],r["unit"],r["page"],r["id"],e.get('mark',''),e.get('quantity',''),e.get('unit','')])
            for m in r.get('measurements',[{'label':'Объём','raw':r['area_raw'],'unit':r['unit']}]):
                measurements.append([r['direction'],r['type'],m['label'],m['raw'],m['unit'],r['id']])
        z.writestr("types.csv",csv_bytes(rows))
        z.writestr("elements.csv",csv_bytes(elements))
        z.writestr("measurements.csv",csv_bytes(measurements))
        for t in result["tables"]:
            z.writestr(f"tables/{t['id']}.csv",csv_bytes(t["rows"]))
            if data is not None:
                z.writestr(f"sources/{t['id']}.png",image_bytes(data,t["page"],t["normalized_bbox"]))
        z.writestr("README.txt","CSV: UTF-8 BOM, разделитель — точка с запятой. В Excel импортируйте столбец Тип как текст, чтобы 1.1 не стал датой.\nПлощадь повторяется для элементов одного типа; суммировать её по слоям нельзя.\nJSON сохраняет строки, числа, координаты и замечания. Таблицы без распознанной структуры выгружены отдельно как исходная сетка.\nОтсутствие замечаний не заменяет визуальную проверку. Исходный PDF не изменён.")
    return buffer.getvalue()


def main():
    parser=argparse.ArgumentParser(description="Выгрузка таблиц PDF без изменения исходника")
    parser.add_argument("pdf",type=Path)
    parser.add_argument("--output",type=Path,required=True)
    parser.add_argument("--page",type=int,action="append")
    args=parser.parse_args()
    if args.output.resolve()==args.pdf.resolve():
        parser.error("Выходной файл не должен совпадать с исходным PDF")
    data=args.pdf.read_bytes()
    result=extract_pdf(data,args.pdf.name,args.page)
    args.output.parent.mkdir(parents=True,exist_ok=True)
    args.output.write_bytes(export_zip(result,data))
    print(f"Таблиц: {len(result['tables'])}; типов: {len(result['records'])}; архив: {args.output}")


if __name__=="__main__":
    main()
