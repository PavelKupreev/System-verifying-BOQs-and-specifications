let manualMappings={};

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
 const direction=field('direction','Раздел ВОР',el('input'));direction.value=t.direction_override||result.records.find(r=>r.table_id===t.id)?.direction||t.title;
 const layers=field('layers','Нумерованные слои / работы',el('input'));layers.type='checkbox';layers.checked=!!t.schema?.layers;
 const button=el('button','Применить разбор столбцов');button.onclick=()=>task(async()=>{
  const payload={table_id:t.id};for(const [name,input] of Object.entries(fields))payload[name]=input.type==='checkbox'?input.checked:input.value;
  const response=await api('table/map',payload);const previous=result.records.filter(r=>r.table_id===t.id);result=await response.json();
  for(const r of previous){delete edits[r.id];delete manualMappings[r.id]}invalidateCheck();await showTable(result.tables.find(v=>v.id===t.id));$('status').textContent='Разбор таблицы обновлён. Запустите проверку ВОР.';
 });form.append(button);panel.append(form);$('records').append(panel);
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
