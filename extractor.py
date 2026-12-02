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

SETTINGS = {"snap_tolerance": 1, "join_tolerance": 2}


def compact(value):
    return re.sub(r"\s+", " ", value or "").strip()


def number(value):
    value = re.sub(r"[\s\u00a0]", "", value or "").replace(",", ".")
    return float(value) if re.fullmatch(r"\d+(?:\.\d+)?", value) else None


def split_elements(text):
    matches = list(re.finditer(r"(?m)^\s*(\d{1,2})[.)]\s+", text or ""))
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
            recognized_boxes = [t.bbox for t, rows in extracted if rows and
                                re.search(r"экспликация|ведомость|спецификация|перечень",
                                          compact(" ".join(v or "" for v in rows[0])), re.I)]
            for table, raw in extracted:
                title = compact(" ".join(v or "" for v in raw[0])) if raw else ""
                known = re.search(r"экспликация|ведомость|спецификация|перечень", title, re.I)
                if not known and not region:
                    continue  # drawing grids and title block
                if not known and any(b[0]-2 <= table.bbox[0] and b[1]-2 <= table.bbox[1]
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
                result["tables"].append(info)
                if header_index is None:
                    info["warnings"].append("Общая таблица: проверьте границы и объединённые ячейки перед использованием")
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
        for table in part["tables"]:
            duplicate = next((t for t in merged["tables"]
                              if all(abs(a-b) < 2 for a,b in zip(t["bbox"], table["bbox"]))), None)
            if duplicate:
                duplicate["zones"].append(index)
                continue
            old_id = table["id"]
            table["id"] = f"p{page_number}-t{len(merged['tables'])+1}"
            table["zones"] = [index]
            merged["tables"].append(table)
            for record in records_by_table.get(old_id, []):
                record["id"] = table["id"] + record["id"][len(old_id):]
                record["table_id"] = table["id"]
                merged["records"].append(record)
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
        rows=[["Раздел","Подраздел","Тип","Наименование","Площадь","Ед.","Состав (исходный текст)","Примечание","Страница","Таблица","Замечания","Проверено"]]
        elements=[["Раздел","Подраздел","Тип","Номер элемента","Элемент","Площадь типа","Ед.","Страница","ID строки"]]
        for r in result["records"]:
            rows.append([r["direction"],r["section"],r["type"],r["name"],r["area_raw"],r["unit"],r["composition"],r["note"],r["page"],r["table_id"],"; ".join(r["warnings"]),"Да" if r.get("reviewed") else "Нет"])
            for e in r["elements"]:
                elements.append([r["direction"],r["section"],r["type"],e["number"],e["text"],r["area_raw"],r["unit"],r["page"],r["id"]])
        z.writestr("types.csv",csv_bytes(rows))
        z.writestr("elements.csv",csv_bytes(elements))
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
