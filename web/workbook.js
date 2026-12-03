let excelMeta=null,excelView=null,selectedCell=null,suggestedPatch=null,cellDirty=false;

function excelControls(){
 for(const button of document.querySelectorAll('[data-cell-pdf],[data-cell-accept]'))button.disabled=busy;
 for(const id of ['excelSheet','excelSection','excelWholeSection','excelCount','excelPage','excelPageGo','excelPrev','excelNext','excelGo','excelStart','excelDownload','clearService','includeMarks'])$(id).disabled=busy||!excelMeta;
 $('excelWholeSection').disabled=busy||!excelMeta||!$('excelSection').value;for(const id of ['excelCount','excelPage','excelPageGo','excelPrev','excelNext','excelGo','excelStart'])$(id).disabled=busy||!excelMeta||$('excelWholeSection').checked;
 for(const id of ['cellSave','cellRevert','cellKind','cellValue','useSuggestion'])$(id).disabled=busy||!selectedCell;
}
function setExcelMeta(meta){
 excelMeta=meta;workbookReady=!!meta;
 if(typeof refreshSchemaDirections==='function')refreshSchemaDirections();
 if(!meta)return;
 const selected=$('excelSheet').value;
 $('excelSheet').replaceChildren();
 for(const sheet of meta.sheets){const option=el('option',sheet.name+(sheet.state==='hidden'?' (скрытый)':''));option.value=sheet.name;$('excelSheet').append(option)}
 if(meta.sheets.some(s=>s.name===selected))$('excelSheet').value=selected;
 updateSectionOptions();
 $('excelInfo').textContent=`${meta.name} · изменено ячеек: ${meta.changes}. Книга сохранена в текущем сеансе; смена PDF её не сбрасывает.`;
}
function updateSectionOptions(){
 const selected=$('excelSection').value;const sections=excelMeta?.sheets.find(s=>s.name===$('excelSheet').value)?.sections||[];
 $('excelSection').replaceChildren(el('option','Весь лист'));$('excelSection').firstChild.value='';
 for(const section of sections){const option=el('option',`${section.name} (${section.start}–${section.end})`);option.value=section.id;$('excelSection').append(option)}
 if(sections.some(s=>s.id===selected))$('excelSection').value=selected;else $('excelWholeSection').checked=false;
}
function colNumber(name){let n=0;for(const ch of name)n=n*26+ch.charCodeAt(0)-64;return n}
function parseAddress(address){const m=/^([A-Z]+)(\d+)$/.exec(address);return {col:colNumber(m[1]),row:+m[2]}}
function mergeOwner(address,merged){
 const p=parseAddress(address);
 for(const range of merged){const [a,b]=range.split(':');const x=parseAddress(a),y=parseAddress(b||a);if(p.col>=x.col&&p.col<=y.col&&p.row>=x.row&&p.row<=y.row)return a}
 return address;
}
async function refreshExcel(start=null){
 if(!excelMeta)return;
 const response=await api('excel/view',{sheet:$('excelSheet').value,start:start??+$('excelStart').value,count:+$('excelCount').value,section:$('excelSection').value||null,whole_section:$('excelWholeSection').checked&&!!$('excelSection').value});
 excelView=await response.json();setExcelMeta(excelView.meta);$('excelStart').value=excelView.start;const pageCount=Math.max(1,Math.ceil((excelView.range_end-excelView.range_start+1)/excelView.count));$('excelPage').value=Math.floor((excelView.start-excelView.range_start)/excelView.count)+1;$('excelPage').max=pageCount;$('excelPageInfo').textContent=`из ${pageCount} · строки ${excelView.start}–${excelView.start+excelView.rows.length-1}`;
 const table=$('excelGrid');table.replaceChildren();const head=el('tr');head.append(el('th','Строка'));for(const col of excelView.columns)head.append(el('th',col));table.append(head);
 const sourceAddresses=new Set((checkReport?.items||[]).filter(i=>i.group?.sheet===excelView.name).flatMap(cellPdfAddresses));
 for(const row of excelView.rows){const tr=el('tr');tr.append(el('th',row.number));for(const cell of row.cells){
  const td=el('td');td.dataset.cell=cell.address;const owner=mergeOwner(cell.address,excelView.merged);
  if(cell.fill)td.style.backgroundColor='#'+cell.fill;
  if(cell.mark){if(cell.mark.startsWith('restore:'))td.style.backgroundColor=cell.mark.slice(8)?'#'+cell.mark.slice(8):'';else{td.classList.add(cell.mark);td.style.backgroundColor=['auto_changed','manual_changed'].includes(cell.mark)?'#bfe5ff':cell.mark==='difference'?'#ffd9d9':(['verified','corrected','accepted'].includes(cell.mark)?'#c6efce':'#fff0bd')}}
  if(cell.edited)td.classList.add('edited');if(cell.bold)td.style.fontWeight='600';
  if(owner!==cell.address){td.classList.add('mergedCell');td.append(el('small','↖ '+owner));td.title='Объединённая ячейка '+owner;td.onclick=()=>task(()=>openExcelCell(excelView.name,owner));}
  else{td.append(el('div',cell.value===null?'':String(cell.value)));td.title=cell.address+' · '+(cell.kind||'blank')+(cell.mark==='manual_changed'?' · Ячейка изменена вручную':cell.mark==='auto_changed'?' · Ячейка изменена автоисправлением по PDF':cell.mark==='verified'?' · Блок совпал по всем проверенным признакам':cell.mark==='corrected'?' · Числа исправлены по PDF; см. оставшиеся замечания':'');td.tabIndex=0;td.onclick=()=>selectExcelCell(cell);td.onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();selectExcelCell(cell)}}}
  const sourceCell=owner===cell.address?cell:excelView.rows.flatMap(r=>r.cells).find(c=>c.address===owner);
  if(sourceCell&&['difference','review'].includes(sourceCell.mark))td.title=sourceCell.pdf_tooltip||'Нет данных PDF для подсказки. Повторите проверку этого листа.';
  if(owner===cell.address&&sourceAddresses.has(owner)){
   const source=el('button','Строка PDF / замечания');source.className='recordsource';source.dataset.cellPdf=owner;source.disabled=busy;
   source.onclick=e=>{e.stopPropagation();task(()=>showCellPdf(excelView.name,owner))};source.onkeydown=e=>e.stopPropagation();td.append(source);
  }
  tr.append(td);
 }table.append(tr)}
}
function cellPdfAddresses(item){
 return [item.group.header_cell,...item.quantities.map(q=>q.cell),...item.composition.map(c=>c.excel?.text_cell),...([item.group.header_row,...item.group.works.map(w=>w.row)].map(row=>'Y'+row))].filter(Boolean);
}
function cellPdfItems(sheet,address){
 return (checkReport?.items||[]).filter(item=>item.group?.sheet===sheet&&cellPdfAddresses(item).includes(address));
}
const cellPdfDialog=el('dialog');cellPdfDialog.id='cellPdfDialog';cellPdfDialog.style.cssText='width:min(1200px,95vw);max-height:90vh;overflow:auto;border:1px solid #bbc8d3;border-radius:10px';document.body.append(cellPdfDialog);
let cellPdfURL=null;
function placeCellPdf(left,top){
 const rect=cellPdfDialog.getBoundingClientRect();cellPdfDialog.style.position='fixed';cellPdfDialog.style.margin='0';
 cellPdfDialog.style.left=Math.max(0,Math.min(left,window.innerWidth-rect.width))+'px';cellPdfDialog.style.top=Math.max(0,Math.min(top,window.innerHeight-Math.min(rect.height,60)))+'px';
}
function pdfDragHandle(handle){
 handle.tabIndex=0;handle.title='Перетащите окно за заголовок. Стрелки — перемещение с клавиатуры.';handle.style.cssText='cursor:move;touch-action:none;user-select:none;display:flex;align-items:center;gap:12px;position:sticky;top:0;background:white;z-index:1;padding:8px;border-bottom:1px solid #dce3e9';
 let drag=null;
 handle.onpointerdown=e=>{if(e.button!==0||e.target.closest('button'))return;const rect=cellPdfDialog.getBoundingClientRect();drag={x:e.clientX,y:e.clientY,left:rect.left,top:rect.top};handle.setPointerCapture(e.pointerId);e.preventDefault()};
 handle.onpointermove=e=>{if(drag)placeCellPdf(drag.left+e.clientX-drag.x,drag.top+e.clientY-drag.y)};
 handle.onpointerup=handle.onpointercancel=()=>{drag=null};
 handle.onkeydown=e=>{if(e.target!==handle||!['ArrowLeft','ArrowRight','ArrowUp','ArrowDown'].includes(e.key))return;e.preventDefault();const r=cellPdfDialog.getBoundingClientRect();placeCellPdf(r.left+(e.key==='ArrowRight'?20:e.key==='ArrowLeft'?-20:0),r.top+(e.key==='ArrowDown'?20:e.key==='ArrowUp'?-20:0))};
}
window.addEventListener('resize',()=>{if(cellPdfDialog.open&&cellPdfDialog.style.left){const r=cellPdfDialog.getBoundingClientRect();placeCellPdf(r.left,r.top)}});
cellPdfDialog.addEventListener('close',()=>{if(cellPdfURL){URL.revokeObjectURL(cellPdfURL);cellPdfURL=null}});
async function showCellPdf(sheet,address){
 const items=cellPdfItems(sheet,address);if(!items.length)throw Error('Сначала повторите проверку для этой ячейки.');
 cellPdfDialog.replaceChildren();const close=el('button','Закрыть');close.onclick=()=>cellPdfDialog.close();const header=el('div');header.dataset.pdfDrag='';const title=el('strong',sheet+' · '+address);title.style.flex='1';header.append(title,close);pdfDragHandle(header);cellPdfDialog.append(header);
 const image=el('img');image.style.width='100%';image.alt='Соответствующая строка исходного PDF';
 async function showSource(r,bbox){const response=await api('image',{page:r.page,bbox});if(cellPdfURL)URL.revokeObjectURL(cellPdfURL);cellPdfURL=URL.createObjectURL(await response.blob());image.src=cellPdfURL;}
 for(const item of items){
  const r=item.pdf,section=el('section');section.append(el('h3',(r.source_filename||checkReport.pdf_filename)+' · стр. '+(r.source_page||r.page)+' · '+r.type));
  const text=el('p',statusLabels[item.status]);text.style.whiteSpace='pre-wrap';section.append(text);
  const source=el('button','Показать строку PDF');source.onclick=()=>task(()=>showSource(r,r.normalized_bbox));section.append(source);
  for(const part of r.source_parts||[]){const more=el('button','Продолжение строки');more.className='secondary';more.onclick=()=>task(()=>showSource(r,part.normalized_bbox));section.append(more)}
  if(['review','difference'].includes(item.status)){
   const accept=el('button','Пропустить замечания этого блока');accept.dataset.cellAccept=r.id;accept.onclick=()=>task(async()=>{
    if(cellDirty)throw Error('Сначала сохраните или отмените открытую правку ячейки.');
    const response=await api('excel/accept',{record_id:r.id,revision:checkReport.revision});const data=await response.json();setExcelMeta(data.excel);checkReport=data.report;renderCheck();await refreshExcel();
    await showCellPdf(sheet,address);
   });section.append(accept,el('p','Принятие относится ко всему указанному блоку проверки; значения Excel не меняются.'));
  }
  for(const c of item.composition.filter(c=>c.excel?.text_cell===address))section.append(el('p',c.message),el('pre',c.pdf||'Элемент не найден в PDF'));
  for(const q of item.quantities.filter(q=>q.cell===address))section.append(el('p',q.message+' · PDF: '+(q.pdf_value??'не распознано')+' '+(q.pdf_unit||r.unit||'')));
  cellPdfDialog.append(section);
 }
 cellPdfDialog.append(image);if(!cellPdfDialog.open)cellPdfDialog.showModal();await showSource(items[0].pdf,items[0].pdf.normalized_bbox);
}
function selectExcelCell(cell,proposal=null){
 if(busy&&proposal===undefined)return;
 if(cellDirty&&!confirm('В поле есть несохранённая правка. Перейти к другой ячейке и отбросить её?'))return;
 selectedCell={...cell,sheet:excelView.name};cellDirty=false;suggestedPatch=null;
 $('cellEditor').hidden=false;$('cellAddress').textContent=excelView.name+' · '+cell.address;
 $('cellKind').value=cell.kind||'blank';$('cellValue').value=cell.value===null?'':String(cell.value);
 $('cellHint').textContent=cell.kind==='formula'?'В ячейке формула. Сохранение числа или текста вместо неё заменит формулу.':'Измените значение и нажмите «Сохранить ячейку». Исходный файл на диске не меняется.';
 $('cellSuggestion').textContent='';$('useSuggestion').hidden=true;
 if(proposal!==null&&proposal!==undefined){
  if(cell.kind==='text'&&/^тип\s/i.test(cell.value||'')){
   const value=String(cell.value).replace(/(\()[\d\s.,]+(?=\s*м[²2])/,'$1'+String(proposal).replace('.',','));
   if(value!==cell.value)suggestedPatch={kind:'text',value};
  }else suggestedPatch={kind:'number',value:proposal};
  if(suggestedPatch){$('cellSuggestion').textContent='Предложение из PDF: '+suggestedPatch.value;$('useSuggestion').hidden=false}
 }
 for(const td of document.querySelectorAll('#excelGrid td.selected'))td.classList.remove('selected');
 document.querySelector(`#excelGrid td[data-cell="${cell.address}"]`)?.classList.add('selected');
 excelControls();
}
async function openExcelCell(sheet,address,proposal=null){
 if(cellDirty&&!confirm('Отбросить несохранённую правку в поле?'))return;
 cellDirty=false;$('excelSheet').value=sheet;
 const row=parseAddress(address).row;const scope=excelMeta.sheets.find(s=>s.name===sheet)?.sections?.find(s=>s.id===$('excelSection').value);if(scope&&(row<scope.start||row>scope.end)){$('excelSection').value='';$('excelWholeSection').checked=false}await refreshExcel(Math.max(1,row-5));
 const cell=excelView.rows.flatMap(r=>r.cells).find(c=>c.address===address);
 if(!cell)throw Error('Ячейка не найдена в текущем листе');
 selectExcelCell(cell,proposal);$('excelPane').scrollIntoView({block:'start'});
}
$('workbook').onchange=()=>task(async()=>{
 const file=$('workbook').files[0];if(!file)return;
 if(excelMeta?.changes&&!confirm('Заменить рабочую книгу? Сначала скачайте её, если нужно сохранить накопленные правки.'))return;
 $('checkStatus').textContent='Читаю Excel…';const response=await api('workbook',file,true);const meta=await response.json();
 selectedCell=null;cellDirty=false;$('cellEditor').hidden=true;$('excelSection').value='';$('excelWholeSection').checked=false;setExcelMeta(meta.excel);invalidateCheck();await refreshExcel(1);
 $('checkStatus').textContent=`Книга загружена. Групп типов: ${meta.groups}. `+meta.warnings.join(' ');
});
$('excelSheet').onchange=()=>task(async()=>{if(cellDirty&&!confirm('Отбросить несохранённую правку в поле?')){$('excelSheet').value=excelView.name;return}selectedCell=null;cellDirty=false;$('cellEditor').hidden=true;$('excelSection').value='';$('excelWholeSection').checked=false;updateSectionOptions();await refreshExcel(1)});
$('excelGo').onclick=()=>task(()=>refreshExcel());
$('excelPrev').onclick=()=>task(()=>refreshExcel(Math.max(excelView.range_start,excelView.start-excelView.count)));
$('excelNext').onclick=()=>task(()=>refreshExcel(Math.min(excelView.range_start+Math.floor((excelView.range_end-excelView.range_start)/excelView.count)*excelView.count,excelView.start+excelView.count)));
$('cellValue').oninput=()=>cellDirty=true;$('cellKind').onchange=()=>cellDirty=true;
$('useSuggestion').onclick=()=>{if(!suggestedPatch)return;$('cellKind').value=suggestedPatch.kind;$('cellValue').value=String(suggestedPatch.value);cellDirty=true};
async function saveCell(revert=false){
 if(!selectedCell)return;
 const address=selectedCell.address,sheet=selectedCell.sheet;let value=$('cellValue').value;const kind=$('cellKind').value;
 if(kind==='blank')value=null;
 if(kind==='boolean'){if(!['true','false'].includes(value.toLowerCase()))throw Error('Введите true или false');value=value.toLowerCase()==='true'}
 const response=await api(revert?'excel/revert':'excel/edit',{sheet,cell:address,revision:excelMeta.revision,patch:{kind,value}});
 setExcelMeta(await response.json());cellDirty=false;invalidateCheck();await refreshExcel();
 const cell=excelView.rows.flatMap(r=>r.cells).find(c=>c.address===address);
 if(cell)selectExcelCell(cell);$('cellHint').textContent=revert?'Исходное значение восстановлено.':'Правка сохранена в рабочей книге. Она войдёт в итоговый Excel.';
}
$('cellSave').onclick=()=>task(()=>saveCell());$('cellRevert').onclick=()=>task(()=>saveCell(true));
$('excelDownload').onclick=()=>task(async()=>{
 if(cellDirty)throw Error('Сначала сохраните правку в открытом поле ячейки.');
 const response=await api('excel/download',{include_marks:$('includeMarks').checked});
 const url=URL.createObjectURL(await response.blob());const a=el('a');a.href=url;a.download=(excelMeta.name.replace(/\.xlsx$/i,'')||'ВОР')+' — итог.xlsx';a.click();setTimeout(()=>URL.revokeObjectURL(url),10000);
 $('excelInfo').textContent=`Итоговая книга скачана. Накоплено правок: ${excelMeta.changes}. Можно продолжать работу с другими PDF.`;
});
window.addEventListener('beforeunload',e=>{if(cellDirty){e.preventDefault();e.returnValue=''}});
task(async()=>{const response=await api('session',{});const state=await response.json();if(state.excel){setExcelMeta(state.excel);await refreshExcel(1)}});

$('excelCount').onchange=()=>task(()=>refreshExcel(excelView?.range_start||1));
$('excelSection').onchange=()=>task(async()=>{if(!$('excelSection').value)$('excelWholeSection').checked=false;await refreshExcel(1)});
$('excelWholeSection').onchange=()=>task(()=>refreshExcel(excelView?.range_start||1));
$('excelPageGo').onclick=()=>task(()=>refreshExcel(excelView.range_start+(Math.min(+$('excelPage').max,Math.max(1,+$('excelPage').value))-1)*+$('excelCount').value));
async function applyNumeric(recordId){
 if(cellDirty)throw Error('Сначала сохраните или отмените открытую правку ячейки.');
 const response=await api(recordId===null?'excel/auto-all':'excel/auto',{record_id:recordId,revision:checkReport.revision});const result=await response.json();
 setExcelMeta(result.excel);checkReport=result.report;selectedCell=null;$('cellEditor').hidden=true;renderCheck();await refreshExcel();
 $('checkStatus').textContent+=` Исправлено ячеек: ${result.applied}.`+(result.skipped.length?' Часть параметров оставлена для ручной проверки.':'');
}

$('clearService').onclick=()=>task(async()=>{const response=await api('excel/clear-service',{revision:excelMeta.revision});const data=await response.json();setExcelMeta(data.excel);checkReport=data.report;if(checkReport)renderCheck();else invalidateCheck();await refreshExcel()});
