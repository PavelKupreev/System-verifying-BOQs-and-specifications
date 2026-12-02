"""Local browser UI. Uploaded PDFs stay in process memory."""
import copy
import json
import secrets
import threading
import webbrowser
from contextlib import contextmanager
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import unquote, urlparse

from checker import read_vor, compare, report_csv
from excel_session import ExcelSession, load_excel, export_excel
from jobs import bounded
from corrections import attach_plans

from extractor import extract_pdf, extract_regions, export_zip, image_bytes, number, split_elements, page_count
from table_schema import schema_records, direction as direction_name

TOKEN = secrets.token_urlsafe(32)
SESSION = {}
LOCK = threading.Lock()
MAX_UPLOAD = 60 * 1024 * 1024


@contextmanager
def session_lock():
    if not LOCK.acquire(timeout=2):
        raise ValueError('Предыдущая операция ещё выполняется. Дождитесь её завершения или остановки по лимиту времени.')
    try:yield
    finally:LOCK.release()


def prepared_result(args):
    result=copy.deepcopy(SESSION["result"])
    edits=args.get("edits",{})
    for r in result["records"]:
        if args.get('mappings',{}).get(r['id']):r['manual_group']=args['mappings'][r['id']]
        if r["id"] in edits:
            r["original"]={key:r[key] for key in ("type","name","area_raw","composition","note")}
            edit=edits[r["id"]]
            for key in ("type","name","area_raw","composition","note"):
                r[key]=str(edit.get(key,r[key]))
            r["reviewed"]=bool(edit.get("reviewed",False))
            r["area"]=number(r["area_raw"])
            if r.get('record_kind')=='product':
                r['elements']=[{'number':1,'text':r['composition']}]
                r['warnings']=[]
                for measure in r.get('measurements',[]):
                    if measure['unit']==r['unit']:measure.update(value=r['area'],raw=r['area_raw'])
            elif r.get('record_kind')!='assembly':
                r["elements"],r["warnings"]=split_elements(r["composition"])
                if r.get('record_kind')=='layers':r['warnings']=[w for w in r['warnings'] if w!='Перед первым элементом есть неразобранный текст']
            if r["area"] is None:r["warnings"].append("Некорректный объём")
            if not r["name"].strip():r["warnings"].append("Отсутствует название")
            if not r["type"].strip():r["warnings"].append("Отсутствует тип")
    ids=args.get("table_ids")
    if ids is not None:
        result["tables"]=[t for t in result["tables"] if t["id"] in ids]
        result["records"]=[r for r in result["records"] if r["table_id"] in ids]
        for r in result['records']:
            if any(p['table_id'] not in ids for p in r.get('source_parts',[])):
                r['warnings'].append('Конструкция продолжается в другой таблице: выберите все её колонки для полной проверки')
    return result


class Handler(BaseHTTPRequestHandler):
    def send(self, data, kind="application/json", status=200, filename=None):
        self.send_response(status)
        self.send_header("Content-Type",kind)
        self.send_header("Content-Length",str(len(data)))
        self.send_header("Cache-Control","no-store")
        self.send_header("X-Content-Type-Options","nosniff")
        if filename:
            self.send_header("Content-Disposition",f'attachment; filename="{filename}"')
        self.end_headers()
        self.wfile.write(data)

    def payload(self, value, status=200):
        self.send(json.dumps(value,ensure_ascii=False).encode(),status=status)

    def do_GET(self):
        route=urlparse(self.path)
        if route.path=="/":
            html=Path(__file__).with_name("web").joinpath("index.html").read_text(encoding="utf-8")
            return self.send(html.replace("__TOKEN__",TOKEN).encode(),"text/html; charset=utf-8")
        if route.path in ('/workbook.js','/schema.js'):
            return self.send(Path(__file__).with_name('web').joinpath(route.path[1:]).read_bytes(),'text/javascript; charset=utf-8')
        self.payload({"error":"Не найдено"},404)

    def do_POST(self):
        if self.headers.get("X-Session-Token")!=TOKEN:
            return self.payload({"error":"Откройте приложение заново"},403)
        try:
            size=int(self.headers.get("Content-Length","0"))
            if size<=0 or size>MAX_UPLOAD:
                return self.payload({"error":"Допустим файл размером до 60 МБ"},413)
            body=self.rfile.read(size)
            with session_lock():
                if self.path=="/api/upload":
                    if not body.startswith(b"%PDF-"):
                        raise ValueError("Выберите PDF-файл")
                    count=bounded(page_count,body,timeout=30)
                    SESSION.pop('result',None)
                    SESSION.pop('report',None)
                    SESSION.pop('compare_input',None)
                    SESSION.update(data=body,filename="document.pdf",count=count)
                    return self.payload({"pages":count})
                if self.path=="/api/workbook":
                    sheets,workbook=bounded(load_excel,body,timeout=45)
                    excel=ExcelSession(body,Path(unquote(self.headers.get('X-Filename','workbook.xlsx'))).name,sheets)
                    excel.groups=workbook
                    SESSION['excel']=excel
                    SESSION.pop('report',None)
                    return self.payload({'groups':len(workbook['groups']),'warnings':workbook['warnings'],'excel':excel.meta()})
                args=json.loads(body)
                if self.path=="/api/session":
                    excel=SESSION.get('excel')
                    return self.payload({'excel':excel.meta() if excel else None})
                if self.path.startswith('/api/excel/'):
                    excel=SESSION.get('excel')
                    if excel is None:raise ValueError('Сначала загрузите Excel')
                    if self.path=='/api/excel/view':
                        return self.payload(excel.view(args['sheet'],args.get('start',1),args.get('count',50),args.get('section'),bool(args.get('whole_section',False))))
                    if self.path=='/api/excel/auto':
                        report=SESSION.get('report');context=SESSION.get('compare_input')
                        if not report or not context:raise ValueError('Сначала выполните проверку')
                        if args.get('revision')!=excel.revision or report.get('revision')!=excel.revision:
                            raise ValueError('Результат проверки устарел. Повторите проверку перед автоисправлением.')
                        item=next((i for i in report['items'] if i['pdf']['id']==args.get('record_id')),None)
                        if not item:raise ValueError('Блок проверки не найден')
                        plan=item['auto_plan']
                        if not plan['changes']:raise ValueError('В этом блоке нет однозначных численных исправлений')
                        candidate=copy.deepcopy(excel)
                        candidate.apply_plan(plan)
                        candidate.groups=bounded(read_vor,candidate.original,candidate.patches,timeout=30)
                        updated=bounded(compare,context,candidate.groups,report['tolerance'],report['rules']['exclude_all_structural'],timeout=30)
                        candidate.annotate(updated)
                        attach_plans(updated,candidate)
                        SESSION['excel']=candidate;SESSION['report']=updated
                        return self.payload({'report':updated,'excel':candidate.meta(),'applied':len(plan['changes']),'skipped':plan['skipped']})
                    if self.path in ('/api/excel/edit','/api/excel/revert'):
                        if args.get('revision')!=excel.revision:raise ValueError('Книга изменилась в другом окне. Обновите лист и повторите правку.')
                        patch=args.get('patch')
                        if self.path.endswith('/revert'):
                            patch=excel.sheet(args['sheet'])['cells'].get(args['cell'],{'kind':'blank','value':None})
                        excel.edit(args['sheet'],args['cell'],patch,bool(args.get('keep_mark',True)))
                        SESSION.pop('report',None)
                        return self.payload(excel.meta())
                    if self.path=='/api/excel/download':
                        output=bounded(export_excel,excel.original,excel.patches,excel.marks,bool(args.get('include_marks',True)),timeout=45)
                        return self.send(output,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',filename='VOR-final.xlsx')
                    raise ValueError('Неизвестная операция с Excel')
                if "data" not in SESSION:
                    raise ValueError("Сначала загрузите PDF")
                if self.path=='/api/table/map':
                    result=copy.deepcopy(SESSION.get('result'))
                    if not result:raise ValueError('Сначала извлеките таблицы')
                    table=next((t for t in result['tables'] if t['id']==args.get('table_id')),None)
                    if table is None:raise ValueError('Таблица не найдена')
                    count=max(map(len,table['rows']))
                    header=int(args['header'])-1;name=int(args['name']);mark=int(args['mark']);volume=int(args['volume']);note=int(args.get('note',-1))
                    if not 0<=header<len(table['rows'])-1 or any(not 0<=c<count for c in (name,volume)) or not -1<=mark<count or not -1<=note<count:
                        raise ValueError('Проверьте номера строки заголовков и столбцов')
                    if len({name,volume,mark} if mark>=0 else {name,volume})!=(3 if mark>=0 else 2):raise ValueError('Выберите разные столбцы')
                    unit=str(args.get('unit','')).strip()
                    if not unit:raise ValueError('Укажите единицу объёма')
                    table['schema_override']={'header':header,'name':name,'mark':mark if mark>=0 else None,'note':note if note>=0 else None,'designation':None,'unit':None,
                                              'measures':{volume:('Объём',unit)},'layers':bool(args.get('layers'))}
                    table['direction_override']=direction_name(args.get('direction') or table['title'])
                    table['warnings']=[]
                    page=next(p for p in result['pages'] if p['number']==table['page'])
                    x,y=page['bbox'][:2]
                    records=schema_records(table,table['row_boxes'],lambda b:[(b[0]-x)/page['width'],(b[1]-y)/page['height'],(b[2]-x)/page['width'],(b[3]-y)/page['height']])
                    if not records:raise ValueError('По выбранным столбцам строки не распознаны. Проверьте настройки и границы таблицы.')
                    result['records']=[r for r in result['records'] if r['table_id']!=table['id']]+records
                    SESSION['result']=result;SESSION.pop('report',None);SESSION.pop('compare_input',None)
                    return self.payload(result)
                if self.path=="/api/compare":
                    SESSION.pop('report',None)
                    if 'result' not in SESSION or 'excel' not in SESSION:
                        raise ValueError('Сначала извлеките PDF и загрузите Excel')
                    prepared=prepared_result(args)
                    excel=SESSION['excel']
                    if excel.groups is None:excel.groups=bounded(read_vor,excel.original,excel.patches,timeout=30)
                    if not excel.groups['groups']:raise ValueError('В Excel не найдены строки ВОР. Проверьте заголовки и структуру книги.')
                    report=bounded(compare,prepared,excel.groups,args.get('tolerance',0),bool(args.get('exclude_structural',False)),timeout=30)
                    if not any(item['group'] for item in report['items']):
                        report['warnings'].append('Не удалось сопоставить позиции этой страницы с Excel. Проверьте разделы и марки. Непроверенные таблицы перечислены ниже; Excel и правки сохранены.')
                    excel.annotate(report)
                    attach_plans(report,excel)
                    SESSION['compare_input']=prepared
                    SESSION['report']=report
                    return self.payload(report)
                if self.path=="/api/report":
                    if 'report' not in SESSION:raise ValueError('Сначала запустите проверку')
                    return self.send(report_csv(SESSION['report']),'text/csv; charset=utf-8',filename='comparison.csv')
                if self.path=="/api/extract":
                    if args.get("regions") is not None:
                        result=bounded(extract_regions,SESSION["data"],args.get("filename","document.pdf"),
                                               int(args.get("page",1)),args["regions"],timeout=60)
                    else:
                        result=bounded(extract_pdf,SESSION["data"],args.get("filename","document.pdf"),
                                       [int(args.get("page",1))],args.get("region"),timeout=60)
                    SESSION["result"]=result
                    return self.payload(result)
                if self.path=="/api/image":
                    return self.send(bounded(image_bytes,SESSION["data"],int(args.get("page",1)),args.get("bbox"),6500,timeout=30),"image/png")
                if self.path=="/api/export":
                    if "result" not in SESSION:
                        raise ValueError("Сначала извлеките таблицы")
                    result=prepared_result(args)
                    return self.send(bounded(export_zip,result,SESSION["data"],timeout=60),"application/zip",filename="pdf-tables.zip")
                self.payload({"error":"Не найдено"},404)
        except TimeoutError as exc:
            self.payload({'error':str(exc)},504)
        except (BrokenPipeError,ConnectionResetError):
            pass
        except Exception as exc:
            self.payload({"error":str(exc) or 'Неподдерживаемая структура файла. Попробуйте другую область страницы.'},400)


def main():
    server=ThreadingHTTPServer(("127.0.0.1",0),Handler)
    url=f"http://127.0.0.1:{server.server_port}"
    print(f"Выгрузка PDF: {url}\nОстановка: Ctrl+C",flush=True)
    webbrowser.open(url)
    try:server.serve_forever()
    except KeyboardInterrupt:pass
    finally:server.server_close()


if __name__=="__main__":main()
