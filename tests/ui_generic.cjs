// Arguments: Playwright module, Python executable, directory containing source sheets, VOR XLSX.
const {chromium}=require(process.argv[2]);const {spawn}=require('node:child_process');const fs=require('node:fs');const path=require('node:path');
(async()=>{
 const server=spawn(process.argv[3],['-u','-c',"from app import Handler,ThreadingHTTPServer; s=ThreadingHTTPServer(('127.0.0.1',0),Handler); print(s.server_port,flush=True); s.serve_forever()"],{windowsHide:true,stdio:['ignore','pipe','pipe']});server.stderr.on('data',()=>{});
 const port=await new Promise((resolve,reject)=>{server.stdout.once('data',b=>resolve(Number(b.toString().trim())));server.once('error',reject)});let browser;
 try{
  browser=await chromium.launch({headless:true,executablePath:'C:/Program Files/Google/Chrome/Application/chrome.exe'});const page=await browser.newPage({viewport:{width:1500,height:1000}});const errors=[];page.on('pageerror',e=>errors.push(e.message));
  await page.goto('http://127.0.0.1:'+port);
  await page.locator('#workbook').setInputFiles(process.argv[5]);await page.waitForFunction(()=>excelMeta&&!busy,null,{timeout:60000});
  async function upload(prefix){const file=fs.readdirSync(process.argv[4]).find(f=>f.startsWith(prefix)&&f.endsWith('.pdf'));await page.locator('#file').setInputFiles(path.join(process.argv[4],file));await page.waitForFunction(()=>ready&&!busy,null,{timeout:45000});await page.locator('#extract').click();await page.waitForFunction(()=>result&&!busy,null,{timeout:90000});await page.locator('#compare').click();await page.waitForFunction(()=>checkReport&&!busy,null,{timeout:60000})}
  await upload('25-');
  if(await page.evaluate(()=>checkReport.items.filter(i=>i.pdf.record_kind==='product').length)!==18)throw Error('Missing specifications');
  const rm=await page.evaluate(()=>checkReport.items.find(i=>i.pdf.type==='РМ1'));if(rm.group.header_row!==273||rm.status!=='match')throw Error('Wrong product match');
  const seam=await page.evaluate(()=>checkReport.items.find(i=>i.pdf.direction==='Шумоизоляционные швы'));const detail=page.locator(`[data-record-id="${seam.pdf.id}"]`);await detail.locator('summary').first().click();await detail.locator('[data-auto-fix]').click();await page.waitForFunction(()=>!busy&&excelMeta.changes>0,null,{timeout:60000});
  const changes=await page.evaluate(()=>excelMeta.changes);
  await page.evaluate(async()=>{await openExcelCell(checkReport.items.find(i=>i.pdf.direction==='Шумоизоляционные швы').group.sheet,'D281')});
  if(!await page.locator('[data-cell="D281"]').getAttribute('class').then(c=>c.includes('auto_changed')))throw Error('Auto highlight lost');
  const rawId=await page.evaluate(()=>result.tables.find(t=>t.kind==='raw').id);for(const cb of await page.locator('[data-table]').all())await cb.uncheck();await page.locator(`[data-table="${rawId}"]`).check();await page.locator('#compare').click();await page.waitForFunction(()=>checkReport&&!busy);if(await page.evaluate(()=>checkReport.table_coverage[0].status)!=='unparsed')throw Error('Unknown table hidden');
  // Manually re-map a product table through the browser form, preserving the workbook.
  const productId=await page.evaluate(()=>result.tables.find(t=>t.title.includes('лотков автостоянки')).id);
  await page.locator(`#tables label`).filter({has:page.locator(`[data-table="${productId}"]`)}).locator('button').click();await page.waitForFunction(()=>!busy);
  const mapping=page.locator('#records > details');await mapping.locator('summary').click();await mapping.getByRole('button',{name:'Применить разбор столбцов'}).click();await page.waitForFunction(()=>!busy);if(await page.locator('#appError').isVisible())throw Error(await page.locator('#appError').textContent());
  console.log('Sheet 25: 18 product rows, auto correction, blue cells, coverage and column mapping OK');
  await upload('35-');if(await page.evaluate(()=>result.records.length)!==73)throw Error('Finishing missing rows');
  const ceiling=await page.evaluate(()=>checkReport.items.find(i=>i.pdf.type==='П1'));if(ceiling.pdf.elements.length!==6||ceiling.group.header_row!==1015)throw Error('Ceiling composition/section wrong');
  const missing=await page.evaluate(()=>checkReport.items.find(i=>i.pdf.type==='П1.1'));const missingBox=page.locator(`[data-record-id="${missing.pdf.id}"]`);await missingBox.locator('summary').first().click();const manual=missingBox.locator('details').filter({has:page.getByText('Выбрать соответствие Excel вручную',{exact:true})});await manual.locator('summary').click();await manual.getByRole('button',{name:'Сопоставить и проверить',exact:true}).click();await page.waitForFunction(()=>checkReport&&!busy);if(!await page.evaluate(id=>checkReport.items.find(i=>i.pdf.id===id).group,missing.pdf.id))throw Error('Manual selection failed');
  await page.locator('#collapseAll').click();if(await page.locator('#checkResults details[open]').count())throw Error('Collapse failed');console.log('Sheet 35: 73 records, numbered composition and manual matching OK');
  await upload('31-');if(await page.evaluate(()=>result.records.length)!==17)throw Error('Glazing missing assemblies');
  const glazing=await page.evaluate(()=>checkReport.items[0]);if(!glazing.quantities.some(q=>q.embedded))throw Error('Embedded quantities missing');
  await page.locator(`[data-record-id="${glazing.pdf.id}"] > summary`).click();await page.locator('#checkResults').scrollIntoViewIfNeeded();await page.screenshot({path:'tmp/pdfs/generic-review.png'});
  if(await page.evaluate(()=>excelMeta.changes)!==changes)throw Error('PDF upload lost edits');
  const download=page.waitForEvent('download',{timeout:60000});await page.locator('#excelDownload').click();await (await download).saveAs('tmp/pdfs/generic-final.xlsx');
  if(errors.length)throw Error(errors.join(';'));console.log('Sheet 31: 17 assemblies, nested counts, preserved Excel session and export OK');
 }finally{if(browser)await browser.close();server.kill()}
})().catch(e=>{console.error(e);process.exit(1)});
