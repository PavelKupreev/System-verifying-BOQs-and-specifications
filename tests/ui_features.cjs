const {chromium}=require(process.argv[2]);const {spawn}=require('node:child_process');
(async()=>{
 const server=spawn(process.argv[3],['-u','-c',"from app import Handler,ThreadingHTTPServer; s=ThreadingHTTPServer(('127.0.0.1',0),Handler); print(s.server_port,flush=True); s.serve_forever()"],{windowsHide:true,stdio:['ignore','pipe','pipe']});server.stderr.on('data',()=>{});
 const port=await new Promise((resolve,reject)=>{server.stdout.once('data',b=>resolve(Number(b.toString().trim())));server.once('error',reject)});let browser;
 try{
 browser=await chromium.launch({headless:true,executablePath:'C:/Program Files/Google/Chrome/Application/chrome.exe'});const page=await browser.newPage({viewport:{width:1550,height:1100}});const errors=[];page.on('pageerror',e=>errors.push(e.message));
 await page.goto('http://127.0.0.1:'+port);await page.locator('#file').setInputFiles(process.argv[4]);await page.waitForFunction(()=>ready&&!busy,null,{timeout:45000});await page.locator('#extract').click();await page.waitForFunction(()=>result&&!busy,null,{timeout:80000});
 await page.locator('#workbook').setInputFiles(process.argv[5]);await page.waitForFunction(()=>excelMeta&&!busy,null,{timeout:60000});await page.locator('#compare').click();await page.waitForFunction(()=>checkReport&&!busy,null,{timeout:60000});
 const matched=await page.evaluate(()=>checkReport.items.find(i=>i.pdf.type==='3.2'));if(matched.status!=='match')throw Error('Type 3.2 not matched');
 for(let r=44;r<=48;r++){const mark=await page.locator(`#excelGrid [data-cell="A${r}"]`).getAttribute('class');if(!mark.includes('verified'))throw Error('Missing green mark A'+r)}
 await page.locator('#excelSection').selectOption('9');await page.waitForFunction(()=>!busy);await page.locator('#excelWholeSection').check();await page.waitForFunction(()=>!busy);
 if(await page.evaluate(()=>excelView.rows.length)!==239)throw Error('Incomplete floors section');
 await page.locator('#excelWholeSection').uncheck();await page.waitForFunction(()=>!busy);await page.locator('#excelCount').selectOption('100');await page.waitForFunction(()=>!busy);if(await page.evaluate(()=>excelView.rows.length)!==100)throw Error('Page size ignored');
 await page.locator('#excelPage').fill('2');await page.locator('#excelPageGo').click();await page.waitForFunction(()=>!busy);if(await page.evaluate(()=>excelView.start)!==109)throw Error('Wrong page boundary');
 await page.locator('#excelSection').selectOption('770');await page.waitForFunction(()=>!busy);await page.locator('#excelWholeSection').check();await page.waitForFunction(()=>!busy);if(await page.evaluate(()=>excelView.rows.length)!==65)throw Error('Incomplete glazing section');
 const first=page.locator('#checkResults > details[data-record-id]').first();await first.locator('summary').first().click();await first.locator('details summary').first().click();await page.locator('#collapseAll').click();if(await page.locator('#checkResults details[open]').count())throw Error('Collapse all failed');
 await first.locator('summary').first().click();await first.locator('[data-auto-fix]').click();await page.waitForFunction(()=>!busy&&excelMeta.changes===13,null,{timeout:80000});
 if(await page.evaluate(()=>checkReport.items[0].status)!=='match')throw Error('Auto correction did not reconcile block');
 await page.locator('#excelSection').selectOption('9');await page.waitForFunction(()=>!busy);for(let r=12;r<=17;r++){if(!await page.locator(`#excelGrid [data-cell="A${r}"]`).getAttribute('class').then(c=>c.includes('verified')))throw Error('Corrected block not green')}
 for(const cell of ['A11',...Array.from({length:6},(_,i)=>['D'+(i+12),'E'+(i+12)]).flat()]){const color=await page.locator(`#excelGrid [data-cell="${cell}"]`).evaluate(el=>getComputedStyle(el).backgroundColor);if(color!=='rgb(191, 229, 255)')throw Error('Missing blue mark '+cell)}
 await page.locator('#excelPane').scrollIntoViewIfNeeded();await page.screenshot({path:'tmp/pdfs/sections-green.png'});
 const download=page.waitForEvent('download',{timeout:60000});await page.locator('#excelDownload').click();await (await download).saveAs('tmp/pdfs/auto-final.xlsx');
 if(errors.length)throw Error(errors.join(';'));
 console.log('Sections, variable pagination, green type 3.2, collapse all, 13 numeric corrections and full XLSX export: OK');
 }finally{if(browser)await browser.close();server.kill()}
})().catch(e=>{console.error(e);process.exit(1)});
