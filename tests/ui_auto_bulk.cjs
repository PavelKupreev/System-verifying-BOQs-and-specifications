const {chromium}=require(process.argv[2]);const {spawn}=require('node:child_process');const fs=require('node:fs');const path=require('node:path');
(async()=>{
 const code=`import json
from pathlib import Path
import app,templates
templates.STORE=Path('tmp/pdfs/ui-auto-bulk-templates.json')
r=json.loads(Path('tmp/pdfs/25-new.json').read_text(encoding='utf-8'))
t=next(t for t in r['tables'] if t['title']=='Спецификация решеток лотков')
templates.save_template(t['title'],{'header':2,'mark':0,'name':2,'volume':3,'note':4,'unit':'шт','direction':'Решетки лотков','layers':False},t['rows'])
s=app.ThreadingHTTPServer(('127.0.0.1',0),app.Handler);print(s.server_port,flush=True);s.serve_forever()`;
 const server=spawn(process.argv[3],['-u','-c',code],{windowsHide:true,stdio:['ignore','pipe','pipe']});server.stderr.on('data',()=>{});let browser;
 try{
  const port=await new Promise((resolve,reject)=>{server.stdout.once('data',b=>resolve(Number(b.toString().trim())));server.once('error',reject)});
  browser=await chromium.launch({headless:true,executablePath:'C:/Program Files/Google/Chrome/Application/chrome.exe'});const page=await browser.newPage();const errors=[];page.on('pageerror',e=>errors.push(e.message));await page.goto('http://127.0.0.1:'+port);
  await page.locator('#workbook').setInputFiles(process.argv[5]);await page.waitForFunction(()=>excelMeta&&!busy,null,{timeout:60000});
  const file=fs.readdirSync(process.argv[4]).find(f=>f.startsWith('25-')&&f.endsWith('.pdf'));await page.locator('#file').setInputFiles(path.join(process.argv[4],file));await page.waitForFunction(()=>ready&&!busy,null,{timeout:45000});await page.locator('#extract').click();await page.waitForFunction(()=>result&&!busy,null,{timeout:90000});
  if(!await page.evaluate(()=>result.tables.find(t=>t.title==='Спецификация решеток лотков').auto_template))throw Error('Template not applied automatically');
  await page.locator('#compare').click();await page.waitForFunction(()=>checkReport&&!busy,null,{timeout:60000});
  const plan=await page.evaluate(()=>checkReport.bulk_plan);if(!plan.changes.length)throw Error('Bulk plan empty');fs.writeFileSync('tmp/pdfs/bulk-plan.json',JSON.stringify(plan));
  await page.locator('#autoAll').click();await page.waitForFunction(()=>excelMeta.changes>0&&!busy,null,{timeout:90000});
  if(await page.evaluate(()=>excelMeta.changes)!==plan.changes.length)throw Error('Partial bulk application');
  const first=plan.changes[0];await page.evaluate(async c=>{await openExcelCell(c.sheet,c.cell)},first);if(!await page.locator(`[data-cell="${first.cell}"]`).getAttribute('class').then(c=>c.includes('auto_changed')))throw Error('Missing blue marking');
  const download=page.waitForEvent('download',{timeout:60000});await page.locator('#excelDownload').click();await (await download).saveAs('tmp/pdfs/bulk-final.xlsx');
  if(errors.length)throw Error(errors.join(';'));console.log('Auto template + '+plan.changes.length+' bulk changes + recheck + blue cells + export: OK');
 }finally{if(browser)await browser.close();server.kill()}
})().catch(e=>{console.error(e);process.exit(1)});
