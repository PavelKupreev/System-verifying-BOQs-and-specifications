let manualMappings={};

function renderBulkPlan(report){
 const plan=report.bulk_plan;if(!plan)return;
 const panel=el('details');panel.id='bulkPreview';panel.append(el('summary',`Общее автоисправление: ${plan.changes.length} ячеек; пояснения и пропуски: ${plan.skipped.length}`));
 panel.append(el('p','Общая кнопка применяет перечисленные однозначные исправления из текущего отчёта выбранных таблиц PDF. Изменённые ячейки станут голубыми. Неоднозначные соответствия, формулы и противоречивые предложения остаются для ручной проверки. После применения проверка повторяется.'));
 for(const change of plan.changes)panel.append(el('p',`${change.sheet}!${change.cell}: ${change.before.value??'пусто'} → ${change.after.value??'пусто'}`));
 for(const message of plan.skipped)panel.append(el('p',message));$('checkResults').append(panel);
}

function refreshSchemaDirections(){
 for(const select of document.querySelectorAll('[data-vor-directions]')){
  const wanted=select.value||select.dataset.preferred||'';select.replaceChildren();
  const blank=el('option',excelMeta?'Выберите раздел ВОР':'Сначала загрузите Excel');blank.value='';select.append(blank);
  for(const value of excelMeta?.directions||[]){const o=el('option',value);o.value=value;select.append(o)}
  select.value=[...select.options].some(o=>o.value===wanted)?wanted:'';select.disabled=!excelMeta;
 }
}

function renderSourceContinuations(record,container){
 const parts={};for(const part of record.source_parts||[]){if(part.table_id===record.table_id)continue;(parts[part.table_id]??=[]).push(part.normalized_bbox)}
 for(const [id,boxes] of Object.entries(parts)){
  const bbox=[Math.min(...boxes.map(b=>b[0])),Math.min(...boxes.map(b=>b[1])),Math.max(...boxes.map(b=>b[2])),Math.max(...boxes.map(b=>b[3]))];
  const button=el('button','Показать продолжение PDF');button.className='secondary';button.onclick=()=>task(async()=>{const response=await api('image',{page:record.page,bbox});const img=$('sourceDialog').querySelector('img');if(img.dataset.url)URL.revokeObjectURL(img.dataset.url);const url=URL.createObjectURL(await response.blob());img.src=url;img.dataset.url=url;$('sourceDialog').showModal()});container.append(button);
 }
}

function renderSchemaEditor(t){
 if(t.kind==='elements')return;
 const panel=el('details');panel.append(el('summary','Настроить столбцы таблицы'));
 panel.append(el('p','Для другого шаблона укажите столбцы и раздел ВОР. Номер строки заголовков отсчитывается от начала показанной таблицы. Для таблицы с несколькими объёмами настройка выбирает один из них.'));
 const fields={},form=el('div');form.className='toolbar';
 function field(name,label,input){const wrap=el('label',label+' ');wrap.append(input);fields[name]=input;form.append(wrap);return input}
 const header=field('header','Строка заголовков',el('input'));header.type='number';header.min=1;header.max=t.rows.length-1;header.value=(t.schema?.header??1)+1;
 const count=Math.max(...t.rows.map(r=>r.length));
 for(const [name,label,initial] of [['mark','Тип / марка',t.schema?.mark??-1],['name','Описание / состав',t.schema?.name??0],['volume','Объём',t.schema?Object.keys(t.schema.measures)[0]:count-1],['note','Примечание / характеристики',t.schema?.note??-1]]){
  const select=el('select');if(name==='mark'||name==='note'){const option=el('option',name==='mark'?'Без марки — по названию':'Нет столбца');option.value=-1;select.append(option)}
  for(let c=0;c<count;c++){const option=el('option',`${c+1}: ${(t.rows[header.value-1]?.[c]||'').slice(0,60)}`);option.value=c;select.append(option)}select.value=initial;field(name,label,select);
 }
 const unit=field('unit','Единица объёма',el('input'));unit.value=t.schema?Object.values(t.schema.measures)[0][1]:'шт';unit.style.width='80px';
 const direction=field('direction','Раздел ВОР',el('select'));direction.dataset.vorDirections='1';direction.dataset.preferred=t.direction_override||result.records.find(r=>r.table_id===t.id)?.direction||'';
 const layers=field('layers','Нумерованные слои / работы',el('input'));layers.type='checkbox';layers.checked=!!t.schema?.layers;
 function settings(){const payload={};for(const [name,input] of Object.entries(fields))payload[name]=input.type==='checkbox'?input.checked:input.value;return payload}
 function refreshColumnLabels(){for(const role of ['mark','name','volume','note'])for(const option of fields[role].options){const c=+option.value;if(c>=0)option.textContent=`${c+1}: ${(t.rows[+header.value-1]?.[c]||'').slice(0,60)}`}}
 header.onchange=refreshColumnLabels;
 const library=el('div');library.className='toolbar';const saved=el('select');saved.setAttribute('aria-label','Сохранённый шаблон');
 const templateName=el('input');templateName.placeholder='Название шаблона';templateName.setAttribute('aria-label','Название шаблона');
 const notice=el('p');notice.setAttribute('role','status');
 function showTemplates(templates,selected=saved.value){saved.replaceChildren();const empty=el('option','Выберите шаблон');empty.value='';saved.append(empty);for(const template of templates){const o=el('option',template.name);o.value=template.name;saved.append(o)}saved.value=[...saved.options].some(o=>o.value===selected)?selected:''}
 panel.addEventListener('toggle',()=>{if(panel.open)task(async()=>{const response=await api('templates/list',{});showTemplates((await response.json()).templates)})});
 const load=el('button','Подставить шаблон');load.className='secondary';load.onclick=()=>task(async()=>{
  if(!saved.value)throw Error('Выберите сохранённый шаблон');
  const response=await api('templates/load',{table_id:t.id,name:saved.value});const loaded=await response.json();
  for(const [name,value] of Object.entries(loaded.settings)){const input=fields[name];if(input.type==='checkbox')input.checked=value;else input.value=value}
  const available=(excelMeta?.directions||[]).includes(loaded.settings.direction);direction.dataset.preferred=loaded.settings.direction;refreshSchemaDirections();
  if(!available)loaded.warnings.push('Раздел шаблона отсутствует в текущей ВОР. Выберите раздел из списка.');
  templateName.value=saved.value;refreshColumnLabels();notice.textContent='Настройки подставлены. Проверьте их и нажмите «Применить разбор столбцов». '+loaded.warnings.join(' ');notice.className=loaded.warnings.length?'warn':'';
 });
 const save=el('button','Сохранить шаблон');save.className='secondary';save.onclick=()=>task(async()=>{
  const response=await api('templates/save',{table_id:t.id,name:templateName.value,settings:settings()});showTemplates((await response.json()).templates,templateName.value.trim());notice.textContent='Шаблон сохранён на компьютере и будет доступен после перезапуска.';notice.className='';
 });
 library.append(saved,load,templateName,save);panel.append(library,el('small','Название шаблона, совпадающее с названием таблицы, включает автоматическое применение при извлечении PDF. Сохранение с тем же названием обновляет шаблон. Excel не изменяется.'),notice);
 const button=el('button','Применить разбор столбцов');button.onclick=()=>task(async()=>{
  const payload={table_id:t.id,...settings()};
  const response=await api('table/map',payload);const previous=result.records.filter(r=>r.table_id===t.id);result=await response.json();
  for(const r of previous){delete edits[r.id];delete manualMappings[r.id]}invalidateCheck();updateTableRecognition();await showTable(result.tables.find(v=>v.id===t.id));$('status').textContent='Разбор таблицы обновлён. Запустите проверку ВОР.';
 });form.append(button);panel.append(form);$('records').append(panel);refreshSchemaDirections();
}

function renderManualMatch(item,container){
 const panel=el('details');panel.append(el('summary',item.group?'Изменить соответствие Excel':'Выбрать соответствие Excel вручную'));
 const options=(checkReport.match_options||[]).filter(g=>g.kind===(item.pdf.record_kind||'layers'));
 const direction=el('select');for(const value of [...new Set(options.map(g=>g.direction))]){const o=el('option',value);o.value=value;direction.append(o)}
 if([...direction.options].some(o=>o.value===item.pdf.direction))direction.value=item.pdf.direction;
 const select=el('select');select.style.maxWidth='100%';
 function fill(){select.replaceChildren();for(const [index,g] of options.entries()){if(g.direction!==direction.value)continue;const o=el('option',`${g.sheet}, строка ${g.row}: ${g.label}`);o.value=index;select.append(o)}}
 direction.onchange=fill;fill();
 const apply=el('button','Сопоставить и проверить');apply.disabled=!options.length;
 apply.onclick=()=>{const g=options[Number(select.value)];if(!g)return;manualMappings[item.pdf.id]={sheet:g.sheet,row:g.row};$('compare').click()};
 const clear=el('button','Вернуть автоматический выбор');clear.className='secondary';clear.onclick=()=>{delete manualMappings[item.pdf.id];$('compare').click()};
 panel.append(el('p','Выбор связывает строки для проверки. Он не подтверждает совпадение их содержимого.'),direction,select,apply,clear);container.append(panel);
}
