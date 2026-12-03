"""Virtual page numbers keep multiple source PDFs separate without rewriting them."""
import copy
import io
import zipfile
from extractor import export_zip


def source_page(session, page):
    pages=session.get('pdf_pages',[])
    if not 1<=page<=len(pages):raise ValueError('Страница вне диапазона загруженных PDF')
    ref=pages[page-1]
    return session['pdf_files'][ref['file']]['data'],ref


def identify(result, page, ref):
    result=copy.deepcopy(result)
    prefix=f's{page}-'
    for t in result['tables']:
        t['id']=prefix+t['id'];t['page']=page;t['source_filename']=ref['filename'];t['source_page']=ref['page']
    for r in result['records']:
        r['id']=prefix+r['id'];r['table_id']=prefix+r['table_id'];r['page']=page
        r['source_filename']=ref['filename'];r['source_page']=ref['page']
        for e in r.get('elements',[]):
            if 'table_id' in e:e['table_id']=prefix+e['table_id']
        for p in r.get('source_parts',[])+r.get('drawing_checks',[]):p['table_id']=prefix+p['table_id']
    for p in result['pages']:p['number']=page;p['source_filename']=ref['filename'];p['source_page']=ref['page']
    return result


def accumulate(previous, result, page):
    if not previous:return result
    merged=copy.deepcopy(previous)
    for key in ('tables','records','pages'):
        merged[key]=[v for v in merged[key] if v.get('page',v.get('number'))!=page]+result[key]
    merged['warnings']=list(dict.fromkeys(merged['warnings']+result['warnings']))
    merged['filename']='Набор спецификаций'
    return merged


def export_batch(result, files, pages):
    output=io.BytesIO()
    with zipfile.ZipFile(output,'w',zipfile.ZIP_DEFLATED) as archive:
        for page in sorted({t['page'] for t in result['tables']}):
            ref=pages[page-1];part=copy.deepcopy(result)
            for key in ('tables','records','pages'):
                part[key]=[v for v in part[key] if v.get('page',v.get('number'))==page]
                for v in part[key]:v['number' if key=='pages' else 'page']=ref['page']
            part['filename']=ref['filename']
            archive.writestr(f'{page:03d}-tables.zip',export_zip(part,files[ref['file']]['data']))
    return output.getvalue()
