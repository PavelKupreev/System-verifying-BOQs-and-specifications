// Arguments: Playwright module, Python executable, PDF directory, VOR XLSX.
const {chromium}=require(process.argv[2]);const {spawn}=require('node:child_process');const fs=require('node:fs');const path=require('node:path');
(async()=>{
 const server=spawn(process.argv[3],['-u','-c',"from app import Handler,ThreadingHTTPServer; s=ThreadingHTTPServer(('127.0.0.1',0),Handler); print(s.server_port,flush=True); s.serve_forever()"],{windowsHide:true,stdio:['ignore','pipe','pipe']});server.stderr.on('data',()=>{});
 const port=await new Promise((resolve,reject)=>{server.stdout.once('data',b=>resolve(Number(b.toString().trim())));server.once('error',reject)});let browser;
 try{
  browser=await chromium.launch({headless:true,executablePath:'C:/Program Files/Google/Chrome/Application/chrome.exe'});const page=await browser.newPage();const errors=[];page.on('pageerror',e=>errors.push(e.message));await page.goto('http://127.0.0.1:'+port);
  await page.locator('#workbook').setInputFiles(process.argv[5]);await page.waitForFunction(()=>excelMeta&&!busy,null,{timeout:60000});
  for(const prefix of ['26-','27-','28-','29-','30-','30.1-','30.2-','30.3-']){
   const file=fs.readdirSync(process.argv[4]).find(f=>f.startsWith(prefix)&&f.endsWith('.pdf'));await page.locator('#file').setInputFiles(path.join(process.argv[4],file));await page.waitForFunction(()=>ready&&!busy,null,{timeout:60000});await page.locator('#extract').click();await page.waitForFunction(()=>result&&!busy,null,{timeout:90000});await page.locator('#compare').click();await page.waitForFunction(()=>checkReport&&!busy,null,{timeout:60000});
   const stats=await page.evaluate(()=>({tables:result.tables.length,records:result.records.length,linked:checkReport.items.filter(i=>i.group).length,marks:result.records.map(r=>r.type)}));
   if(!stats.linked)throw Error(prefix+' no matches');
   if(prefix==='30.3-'&&(!stats.marks.includes('Вв-9.11')||stats.records!==21))throw Error('Missing glazing');
   if(prefix==='30.2-'&&stats.records!==23)throw Error('Unexpected glazing count');
   console.log(prefix,stats.tables,stats.records,stats.linked);
  }
  if(errors.length)throw Error(errors.join(';'));
 }finally{if(browser)await browser.close();server.kill()}
})().catch(e=>{console.error(e);process.exit(1)});
