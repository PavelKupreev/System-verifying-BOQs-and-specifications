// Arguments: Playwright module, Python executable, PDF directory, VOR XLSX.
const {chromium}=require(process.argv[2]);const {spawn}=require('node:child_process');const fs=require('node:fs');const path=require('node:path');
(async()=>{
 const server=spawn(process.argv[3],['-u','-c',"from app import Handler,ThreadingHTTPServer; s=ThreadingHTTPServer(('127.0.0.1',0),Handler); print(s.server_port,flush=True); s.serve_forever()"],{windowsHide:true,stdio:['ignore','pipe','pipe']});server.stderr.on('data',()=>{});
 const port=await new Promise((resolve,reject)=>{server.stdout.once('data',b=>resolve(Number(b.toString().trim())));server.once('error',reject)});let browser;
 try{
  browser=await chromium.launch({headless:true,executablePath:'C:/Program Files/Google/Chrome/Application/chrome.exe'});const page=await browser.newPage();const errors=[];page.on('pageerror',e=>errors.push(e.message));await page.goto('http://127.0.0.1:'+port);
  await page.locator('#workbook').setInputFiles(process.argv[5]);await page.waitForFunction(()=>excelMeta&&!busy,null,{timeout:60000});
  if(!await page.evaluate(()=>excelMeta.directions.includes('Отливы')))throw Error('Missing flashing section');
  const names=['31.1-','31.2-'].map(prefix=>path.join(process.argv[4],fs.readdirSync(process.argv[4]).find(f=>f.startsWith(prefix)&&f.endsWith('.pdf'))));
  await page.locator('#file').setInputFiles(names);await page.waitForFunction(()=>ready&&!busy,null,{timeout:60000});
  await page.locator('#extractAll').click();await page.waitForFunction(()=>result&&!busy,null,{timeout:180000});
  if(await page.locator('#tables > details').count()!==2)throw Error('Missing page groups');
  if(await page.evaluate(()=>new Set(result.records.map(r=>r.id)).size!==result.records.length))throw Error('Duplicate IDs');
  if(!await page.evaluate(()=>result.records.some(r=>r.type==='Вн-1.53')))throw Error('Missing last glazing');
  await page.locator('#compare').click();await page.waitForFunction(()=>checkReport&&!busy,null,{timeout:60000});
  for(const block of await page.locator('#tables > details').all()){await block.locator('button').first().click();await page.waitForFunction(()=>!busy);if(await page.locator('#appError').isVisible())throw Error(await page.locator('#appError').textContent())}
  const before=await page.evaluate(()=>result.records.length);await page.locator('#extract').click();await page.waitForFunction(()=>!busy);if(await page.evaluate(()=>result.records.length)!==before)throw Error('Re-extraction duplicates records');
  const download=page.waitForEvent('download',{timeout:90000});await page.locator('#download').click();await(await download).saveAs('tmp/pdfs/batch-export.zip');await page.waitForFunction(()=>!busy);
  console.log('Batch grouping, section list, source images, comparison, re-extraction and ZIP export OK');
  if(errors.length)throw Error(errors.join(';'));
 }finally{if(browser)await browser.close();server.kill()}
})().catch(e=>{console.error(e);process.exit(1)});
