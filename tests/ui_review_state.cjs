// Arguments: Playwright module, Python executable, PDF directory, VOR XLSX.
const {chromium}=require(process.argv[2]);const {spawn}=require('node:child_process');const fs=require('node:fs');const path=require('node:path');
(async()=>{
 const server=spawn(process.argv[3],['-u','-c',"from app import Handler,ThreadingHTTPServer; s=ThreadingHTTPServer(('127.0.0.1',0),Handler); print(s.server_port,flush=True); s.serve_forever()"],{windowsHide:true,stdio:['ignore','pipe','pipe']});server.stderr.on('data',()=>{});
 const port=await new Promise((resolve,reject)=>{server.stdout.once('data',b=>resolve(Number(b.toString().trim())));server.once('error',reject)});let browser;
 try{
  browser=await chromium.launch({headless:true,executablePath:'C:/Program Files/Google/Chrome/Application/chrome.exe'});const page=await browser.newPage();const errors=[];page.on('pageerror',e=>errors.push(e.message));await page.goto('http://127.0.0.1:'+port);
  await page.locator('#workbook').setInputFiles(process.argv[5]);await page.waitForFunction(()=>excelMeta&&!busy,null,{timeout:60000});
  if(!await page.evaluate(()=>excelMeta.directions.includes('Отливы')))throw Error('Missing flashing section');
  const names=['32-','33-'].map(prefix=>path.join(process.argv[4],fs.readdirSync(process.argv[4]).find(f=>f.startsWith(prefix)&&f.endsWith('.pdf'))));
  await page.locator('#file').setInputFiles(names);await page.waitForFunction(()=>ready&&!busy,null,{timeout:60000});
  await page.locator('#extractAllZones').click();await page.waitForFunction(()=>result&&!busy,null,{timeout:180000});
  if(await page.locator('#tables > details').count()!==2)throw Error('Missing page groups');
  if(await page.evaluate(()=>new Set(result.records.map(r=>r.id)).size!==result.records.length))throw Error('Duplicate IDs');
  if(await page.locator('#tables > details[open]').count())throw Error('Sheets should start collapsed');
  const blocks=page.locator('#tables > details');await blocks.nth(0).locator('summary').click();await blocks.nth(1).locator('summary').click();if(await blocks.nth(0).getAttribute('open')!==null)throw Error('Accordion failed');
  await page.locator('#compare').click();await page.waitForFunction(()=>checkReport&&!busy,null,{timeout:60000});
  for(const block of await page.locator('#tables > details').all()){if(await block.getAttribute('open')===null)await block.locator('summary').click();await block.locator('button').first().click();await page.waitForFunction(()=>!busy);if(await page.locator('#appError').isVisible())throw Error(await page.locator('#appError').textContent())}
  if(await page.locator('#checkResults > [data-report-sheet]').count()!==2)throw Error('Missing report sheet groups');
  const note=await page.evaluate(async()=>{const item=checkReport.items.find(i=>i.group&&i.status==='difference');const row=item.group.header_row;const response=await api('excel/view',{sheet:item.group.sheet,start:row,count:1});return(await response.json()).rows[0].cells.find(c=>c.address==='Y'+row)?.value});if(!note||!note.includes('[ВОР:'))throw Error('Missing Y note');
  const id=await page.evaluate(()=>checkReport.items.find(i=>i.group&&['difference','review'].includes(i.status)).pdf.id);
  await page.locator(`[data-record-id="${id}"] > summary`).click();await page.locator(`[data-accept="${id}"]`).click();await page.waitForFunction(()=>!busy);
  if(!await page.evaluate(id=>checkReport.items.find(i=>i.pdf.id===id).accepted,id))throw Error('Acceptance failed');
  let download=page.waitForEvent('download');await page.locator('#excelDownload').click();await(await download).saveAs('tmp/pdfs/accepted.xlsx');await page.waitForFunction(()=>!busy);
  await page.locator('#workbook').setInputFiles(path.resolve('tmp/pdfs/accepted.xlsx'));await page.waitForFunction(()=>excelMeta&&!busy,null,{timeout:60000});await page.locator('#compare').click();await page.waitForFunction(()=>checkReport&&!busy,null,{timeout:60000});
  if(!await page.evaluate(id=>checkReport.items.find(i=>i.pdf.id===id).accepted,id))throw Error('Acceptance lost on reload');
  await page.locator('#clearService').click();await page.waitForFunction(()=>!busy);if(await page.evaluate(()=>checkReport.items.some(i=>i.accepted)))throw Error('Clear failed');
  console.log('Full-page zones, collapsed accordion, acceptance, XLSX reload and cleanup OK');
  if(errors.length)throw Error(errors.join(';'));
 }finally{if(browser)await browser.close();server.kill()}
})().catch(e=>{console.error(e);process.exit(1)});
