// Arguments: Playwright module, Python executable, PDF directory, VOR XLSX.
const {chromium}=require(process.argv[2]);const {spawn}=require('node:child_process');const fs=require('node:fs');const path=require('node:path');
(async()=>{
 const server=spawn(process.argv[3],['-u','-c',"from app import Handler,ThreadingHTTPServer; s=ThreadingHTTPServer(('127.0.0.1',0),Handler); print(s.server_port,flush=True); s.serve_forever()"],{windowsHide:true,stdio:['ignore','pipe','pipe']});server.stderr.on('data',()=>{});
 const port=await new Promise((resolve,reject)=>{server.stdout.once('data',b=>resolve(Number(b.toString().trim())));server.once('error',reject)});let browser;
 try{
  browser=await chromium.launch({headless:true,executablePath:'C:/Program Files/Google/Chrome/Application/chrome.exe'});const page=await browser.newPage();const errors=[];page.on('pageerror',e=>errors.push(e.message));await page.goto('http://127.0.0.1:'+port);
  await page.locator('#workbook').setInputFiles(process.argv[5]);await page.waitForFunction(()=>excelMeta&&!busy,null,{timeout:60000});
  if(!await page.evaluate(()=>excelMeta.directions.includes('Отливы')))throw Error('Missing flashing section');
  const names=['25-','33-'].map(prefix=>path.join(process.argv[4],fs.readdirSync(process.argv[4]).find(f=>f.startsWith(prefix)&&f.endsWith('.pdf'))));
  await page.locator('#file').setInputFiles(names);await page.waitForFunction(()=>ready&&!busy,null,{timeout:60000});
  await page.locator('#extractAllZones').click();await page.waitForFunction(()=>result&&!busy,null,{timeout:180000});
  if(await page.locator('#tables > details').count()!==2)throw Error('Missing page groups');
  if(await page.evaluate(()=>new Set(result.records.map(r=>r.id)).size!==result.records.length))throw Error('Duplicate IDs');
  if(await page.locator('#tables > details[open]').count())throw Error('Sheets should start collapsed');
  const warnings=await page.locator('.unrecognized-table').count();if(!warnings)throw Error('No unrecognized fixture');
  if(await page.evaluate(()=>[...document.querySelectorAll('.unrecognized-table')].some(b=>b.closest('label').querySelector('input').checked)))throw Error('Unknown tables checked by default');
  await page.locator('#compare').click();await page.waitForFunction(()=>checkReport&&!busy,null,{timeout:60000});
  const target=await page.evaluate(()=>{const i=checkReport.items.find(i=>i.group&&i.quantities.some(q=>q.status==='difference'));return {id:i.pdf.id,sheet:i.group.sheet,cell:i.quantities.find(q=>q.status==='difference').cell}});
  await page.evaluate(async t=>{await openExcelCell(t.sheet,t.cell);controls()},target);
  await page.locator(`[data-cell-pdf="${target.cell}"]`).click();await page.waitForFunction(()=>!busy&&document.querySelector('#cellPdfDialog img')?.naturalWidth>0,null,{timeout:60000});
  const before=await page.locator('#cellPdfDialog').boundingBox();const handle=await page.locator('[data-pdf-drag]').boundingBox();await page.mouse.move(handle.x+100,handle.y+15);await page.mouse.down();await page.mouse.move(handle.x+100,handle.y+95,{steps:8});await page.mouse.up();const after=await page.locator('#cellPdfDialog').boundingBox();if(after.y<=before.y+30)throw Error('PDF dialog did not move');
  await page.locator(`[data-cell-accept="${target.id}"]`).click();await page.waitForFunction(()=>!busy,null,{timeout:60000});
  if(!await page.evaluate(id=>checkReport.items.find(i=>i.pdf.id===id).accepted,target.id))throw Error('Cell acceptance failed');
  if(await page.locator(`[data-cell-accept="${target.id}"]`).count())throw Error('Accepted warning still actionable');
  await page.locator('#cellPdfDialog').getByRole('button',{name:'Закрыть',exact:true}).click();
  const mark=await page.evaluate(t=>excelView.rows.flatMap(r=>r.cells).find(c=>c.address===t.cell)?.mark,target);if(mark==='difference'||mark==='review')throw Error('Accepted cell still highlighted');
  console.log('Unknown tables unchecked; cell PDF image and in-place acceptance OK');
  if(errors.length)throw Error(errors.join(';'));
 }finally{if(browser)await browser.close();server.kill()}
})().catch(e=>{console.error(e);process.exit(1)});
