"""Local browser UI. Uploaded PDFs stay in process memory."""
import copy
import json
import secrets
import threading
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

from checker import read_vor, compare, report_csv

from extractor import extract_pdf, extract_regions, export_zip, image_bytes, number, split_elements

TOKEN = secrets.token_urlsafe(32)
SESSION = {}
LOCK = threading.Lock()
MAX_UPLOAD = 60 * 1024 * 1024


def prepared_result(args):
    result=copy.deepcopy(SESSION["result"])
    edits=args.get("edits",{})
    for r in result["records"]:
        if r["id"] in edits:
            r["original"]={key:r[key] for key in ("type","name","area_raw","composition","note")}
            edit=edits[r["id"]]
            for key in ("type","name","area_raw","composition","note"):
                r[key]=str(edit.get(key,r[key]))
            r["reviewed"]=bool(edit.get("reviewed",False))
            r["area"]=number(r["area_raw"])
            r["elements"],r["warnings"]=split_elements(r["composition"])
            if r["area"] is None:r["warnings"].append("Некорректная площадь")
            if not r["name"].strip():r["warnings"].append("Отсутствует название")
            if not r["type"].strip():r["warnings"].append("Отсутствует тип")
    ids=args.get("table_ids")
    if ids is not None:
        result["tables"]=[t for t in result["tables"] if t["id"] in ids]
        result["records"]=[r for r in result["records"] if r["table_id"] in ids]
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
        self.payload({"error":"Не найдено"},404)

    def do_POST(self):
        if self.headers.get("X-Session-Token")!=TOKEN:
            return self.payload({"error":"Откройте приложение заново"},403)
        try:
            size=int(self.headers.get("Content-Length","0"))
            if size<=0 or size>MAX_UPLOAD:
                return self.payload({"error":"Допустим файл размером до 60 МБ"},413)
            body=self.rfile.read(size)
            with LOCK:
                if self.path=="/api/upload":
                    if not body.startswith(b"%PDF-"):
                        raise ValueError("Выберите PDF-файл")
                    import pdfplumber,io
                    with pdfplumber.open(io.BytesIO(body)) as d:
                        count=len(d.pages)
                    SESSION.clear()
                    SESSION.update(data=body,filename="document.pdf",count=count)
                    return self.payload({"pages":count})
                if self.path=="/api/workbook":
                    workbook=read_vor(body)
                    SESSION['workbook']=workbook
                    SESSION.pop('report',None)
                    return self.payload({'groups':len(workbook['groups']),'warnings':workbook['warnings']})
                if "data" not in SESSION:
                    raise ValueError("Сначала загрузите PDF")
                args=json.loads(body)
                if self.path=="/api/compare":
                    if 'result' not in SESSION or 'workbook' not in SESSION:
                        raise ValueError('Сначала извлеките PDF и загрузите Excel')
                    prepared=prepared_result(args)
                    if not prepared['records']:raise ValueError('Выберите таблицы с распознанными типами')
                    report=compare(prepared,SESSION['workbook'],args.get('tolerance',0),bool(args.get('exclude_structural',False)))
                    SESSION['report']=report
                    return self.payload(report)
                if self.path=="/api/report":
                    if 'report' not in SESSION:raise ValueError('Сначала запустите проверку')
                    return self.send(report_csv(SESSION['report']),'text/csv; charset=utf-8',filename='comparison.csv')
                if self.path=="/api/extract":
                    if args.get("regions") is not None:
                        result=extract_regions(SESSION["data"],args.get("filename","document.pdf"),
                                               int(args.get("page",1)),args["regions"])
                    else:
                        result=extract_pdf(SESSION["data"],args.get("filename","document.pdf"),
                                       [int(args.get("page",1))],args.get("region"))
                    SESSION["result"]=result
                    return self.payload(result)
                if self.path=="/api/image":
                    return self.send(image_bytes(SESSION["data"],int(args.get("page",1)),args.get("bbox"),6500),"image/png")
                if self.path=="/api/export":
                    if "result" not in SESSION:
                        raise ValueError("Сначала извлеките таблицы")
                    result=prepared_result(args)
                    return self.send(export_zip(result,SESSION["data"]),"application/zip",filename="pdf-tables.zip")
                self.payload({"error":"Не найдено"},404)
        except Exception as exc:
            self.payload({"error":str(exc)},400)


def main():
    server=ThreadingHTTPServer(("127.0.0.1",0),Handler)
    url=f"http://127.0.0.1:{server.server_port}"
    print(f"Выгрузка PDF: {url}\nОстановка: Ctrl+C",flush=True)
    webbrowser.open(url)
    try:server.serve_forever()
    except KeyboardInterrupt:pass
    finally:server.server_close()


if __name__=="__main__":main()
