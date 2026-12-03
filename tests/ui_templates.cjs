const {chromium}=require(process.argv[2]);const {spawn}=require('node:child_process');const fs=require('node:fs');
(async()=>{
 const store='tmp/pdfs/ui-template-store.json';if(fs.existsSync(store))fs.unlinkSync(store);
 const code=`import sys,json,copy
from pathlib import Path
sys.path.insert(0,'tests')
from test_generic import workbook
from excel_session import ExcelSession,inspect_excel
import app,templates
templates.STORE=Path('${store}')
data=workbook();app.SESSION['excel']=ExcelSession(data,'test.xlsx',inspect_excel(data))
p=next(Path(sys.argv[1]).glob('25-*.pdf'));app.SESSION['data']=p.read_bytes()
r=json.loads(Path('tmp/pdfs/25-new.json').read_text(encoding='utf-8'))
t=next(t for t in r['tables'] if t['title']=='Спецификация решеток лотков')
other=copy.deepcopy(t);other['id']='reordered';other['rows']=[[row[i] for i in [2,4,0,3,1]] for row in other['rows']];other.pop('schema',None);other['kind']='raw'
r['tables']=[t,other];app.SESSION['result']=r
s=app.ThreadingHTTPServer(('127.0.0.1',0),app.Handler);print(s.server_port,flush=True);s.serve_forever()`;
 let server,browser;
 async function start(){server=spawn(process.argv[3],['-u','-c',code,process.argv[4]],{windowsHide:true,stdio:['ignore','pipe','pipe']});server.stderr.on('data',()=>{});return await new Promise((resolve,reject)=>{server.stdout.once('data',b=>resolve(Number(b.toString().trim())));server.once('error',reject)})}
 try{
  browser=await chromium.launch({headless:true,executablePath:'C:/Program Files/Google/Chrome/Application/chrome.exe'});const page=await browser.newPage();const errors=[];page.on('pageerror',e=>errors.push(e.message));
  async function setup(port,reordered){await page.goto('http://127.0.0.1:'+port);await page.waitForFunction(()=>excelMeta&&!busy);const source=JSON.parse(fs.readFileSync('tmp/pdfs/25-new.json','utf8'));const t=source.tables.find(t=>t.title==='Спецификация решеток лотков');if(reordered){t.id='reordered';t.rows=t.rows.map(row=>[2,4,0,3,1].map(i=>row[i]));delete t.schema;t.kind='raw'}source.tables=[t];await page.evaluate(async r=>{result=r;await showTable(r.tables[0])},source);await page.locator('#records > details > summary').click();await page.waitForFunction(()=>!busy)}
  await setup(await start(),false);
  if(await page.locator('[data-vor-directions]').inputValue()!=='Решетки лотков')throw Error('Section list did not select current section');
  await page.getByLabel('Название шаблона',{exact:true}).fill('Решетки тест');await page.getByRole('button',{name:'Сохранить шаблон',exact:true}).click();await page.waitForFunction(()=>!busy);
  if(!fs.existsSync(store))throw Error('Template not persisted');server.kill();await new Promise(resolve=>server.once('exit',resolve));
  await setup(await start(),true);await page.getByLabel('Сохранённый шаблон',{exact:true}).selectOption('Решетки тест');await page.getByRole('button',{name:'Подставить шаблон',exact:true}).click();await page.waitForFunction(()=>!busy);
  const form=page.locator('#records > details .toolbar').last();const selects=form.locator('select');const values=await selects.evaluateAll(nodes=>nodes.map(n=>n.value));
  if(JSON.stringify(values.slice(0,4))!==JSON.stringify(['2','0','3','1']))throw Error('Wrong remapping '+JSON.stringify(values));
  await page.getByRole('button',{name:'Применить разбор столбцов',exact:true}).click();await page.waitForFunction(()=>!busy);
  if(await page.locator('#appError').isVisible())throw Error(await page.locator('#appError').textContent());
  if(await page.evaluate(()=>result.records.filter(r=>r.table_id==='reordered').length)!==2)throw Error('Mapping lost rows');
  if(await page.evaluate(()=>excelMeta.changes)!==0)throw Error('Template changed workbook');
  if(errors.length)throw Error(errors.join(';'));console.log('Section dropdown, template save, server restart, reordered headers, explicit apply, unchanged Excel: OK');
 }finally{if(browser)await browser.close();if(server)server.kill();}
})().catch(e=>{console.error(e);process.exit(1)});
