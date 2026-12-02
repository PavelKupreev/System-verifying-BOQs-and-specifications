let excelMeta=null,excelView=null,selectedCell=null,suggestedPatch=null,cellDirty=false;

function excelControls(){
 for(const id of ['excelSheet','excelSection','excelWholeSection','excelCount','excelPage','excelPageGo','excelPrev','excelNext','excelGo','excelStart','excelDownload','includeMarks'])$(id).disabled=busy||!excelMeta;
 $('excelWholeSection').disabled=busy||!excelMeta||!$('excelSection').value;for(const id of ['excelCount','excelPage','excelPageGo','excelPrev','excelNext','excelGo','excelStart'])$(id).disabled=busy||!excelMeta||$('excelWholeSection').checked;
 for(const id of ['cellSave','cellRevert','cellKind','cellValue','keepCellMark','useSuggestion'])$(id).disabled=busy||!selectedCell;
}
function setExcelMeta(meta){
 excelMeta=meta;workbookReady=!!meta;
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
 for(const row of excelView.rows){const tr=el('tr');tr.append(el('th',row.number));for(const cell of row.cells){
  const td=el('td');td.dataset.cell=cell.address;const owner=mergeOwner(cell.address,excelView.merged);
  if(cell.fill)td.style.backgroundColor='#'+cell.fill;
  if(cell.mark){td.classList.add(cell.mark);td.style.backgroundColor=cell.mark==='auto_changed'?'#bfe5ff':cell.mark==='difference'?'#ffd9d9':(['verified','corrected'].includes(cell.mark)?'#c6efce':'#fff0bd')}
  if(cell.edited)td.classList.add('edited');if(cell.bold)td.style.fontWeight='600';
  if(owner!==cell.address){td.classList.add('mergedCell');td.append(el('small','↖ '+owner));td.title='Объединённая ячейка '+owner;td.onclick=()=>task(()=>openExcelCell(excelView.name,owner));}
  else{td.append(el('div',cell.value===null?'':String(cell.value)));td.title=cell.address+' · '+(cell.kind||'blank')+(cell.mark==='auto_changed'?' · Ячейка изменена автоисправлением по PDF':cell.mark==='verified'?' · Блок совпал по всем проверенным признакам':cell.mark==='corrected'?' · Числа исправлены по PDF; см. оставшиеся замечания':'');td.tabIndex=0;td.onclick=()=>selectExcelCell(cell);td.onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();selectExcelCell(cell)}}}
  tr.append(td);
 }table.append(tr)}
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
 const response=await api(revert?'excel/revert':'excel/edit',{sheet,cell:address,revision:excelMeta.revision,patch:{kind,value},keep_mark:$('keepCellMark').checked});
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
 const response=await api('excel/auto',{record_id:recordId,revision:checkReport.revision});const result=await response.json();
 setExcelMeta(result.excel);checkReport=result.report;selectedCell=null;$('cellEditor').hidden=true;renderCheck();await refreshExcel();
 $('checkStatus').textContent+=` Исправлено ячеек: ${result.applied}.`+(result.skipped.length?' Часть параметров оставлена для ручной проверки.':'');
}
