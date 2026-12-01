const { chromium } = require('playwright');
const assert = require('node:assert/strict');
(async () => {
 const browser = await chromium.launch({headless:true,args:['--no-sandbox']});
 try {
  const page = await browser.newPage({viewport:{width:1440,height:900}});
  const errors=[],external=[];
  page.on('pageerror',error=>errors.push(error.message));
  page.on('request',request=>{if(!request.url().startsWith('http://127.0.0.1:4173/'))external.push(request.url())});
  await page.goto('http://127.0.0.1:4173/',{waitUntil:'networkidle'});
  assert.equal(await page.evaluate(()=>XLSX.version),'0.20.3','bundled Excel library');
  await page.locator('.nav').filter({hasText:/^Данные$/}).click();
  assert.equal(await page.locator('input[type=file]').count(),0);
  assert(await page.getByRole('button',{name:'Импорт Excel / CSV'}).isDisabled());
  assert(await page.getByRole('button',{name:'Экспортировать CSV'}).isEnabled());
  await page.locator('.nav').filter({hasText:/^План-факт$/}).click();
  assert.equal(await page.locator('input[type=file]').count(),0);
  assert(await page.getByRole('button',{name:'Импорт бюджета'}).isDisabled());
  await page.locator('.nav').filter({hasText:/^Дашборд$/}).click();
  console.log('PASS public demo import controls disabled');
  const staticChecks=await page.evaluate(()=>{
   const csv=parseCSV('name;note;price\n"Customer, ""A""";"line 1\nline 2";1200\n');
   const row={date:'2026-02-25',order:'ORD-A',product:'P',category:'Retail',channel:'Website',client:'C',qty:'1',revenue:'1000',cost:'600',type:'sale'};
   const shouldThrow=(rows,part)=>{try{normalizeRows(rows);return false}catch(e){return e.message.includes(part)}};
   return {
    csv:csv[0].name==='Customer, "A"'&&csv[0].note==='line 1\nline 2',
    invalidDate:shouldThrow([{...row,date:'2026-02-30'}],'некорректные'),
    missingCategory:shouldThrow([{...row,category:''}],'некорректные'),
    unknownType:shouldThrow([{...row,type:'refund'}],'неизвестный'),
    duplicate:shouldThrow([row,{...row}],'дубль'),
    valid:normalizeRows([row]).length===1
   }
  });
  for(const [key,value] of Object.entries(staticChecks))assert(value,key);
  const importOutcome=await page.evaluate(async()=>{
   const text='date;order;product;category;channel;client;qty;revenue;cost;type\n2026-02-25;ORD-101;Notebook;Electronics;Website;Demo Client;1;1000;600;sale';
   await importData(new File([text],'facts.csv',{type:'text/csv'}));
   const afterFact={mode:dataMode,length:tx.length,revenue:tx[0].revenue,planMode};
   const book=XLSX.utils.book_new();
   XLSX.utils.book_append_sheet(book,XLSX.utils.json_to_sheet([{month:'2026-02',category:'Electronics',channel:'Website',plan:1200}]),'Plan');
   const binary=XLSX.write(book,{bookType:'xlsx',type:'array'});
   await importPlan(new File([binary],'plan.xlsx',{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
   return {afterFact,afterPlan:{mode:planMode,length:planRows.length,plan:planRows[0]?.plan,stored:!!localStorage.getItem(PLAN_STORAGE_KEY)},sums:{revenue:tx.reduce((a,x)=>a+x.revenue,0),cost:tx.reduce((a,x)=>a+x.cost,0),profit:tx.reduce((a,x)=>a+x.revenue-x.cost,0),gap:tx.reduce((a,x)=>a+x.revenue,0)-planRows.reduce((a,x)=>a+x.plan,0)}};
  });
  assert.deepEqual(importOutcome.afterFact,{mode:'import',length:1,revenue:1000,planMode:'none'});
  assert.deepEqual(importOutcome.afterPlan,{mode:'import',length:1,plan:1200,stored:true});
  assert.deepEqual(importOutcome.sums,{revenue:1000,cost:600,profit:400,gap:-200});
  await page.reload({waitUntil:'networkidle'});
  const restored=await page.evaluate(()=>({mode:dataMode,facts:tx.length,revenue:tx[0]?.revenue,planMode,plan:planRows[0]?.plan}));
  assert.deepEqual(restored,{mode:'import',facts:1,revenue:1000,planMode:'import',plan:1200},'atomic plan/fact after reload');
  page.on('dialog',dialog=>dialog.accept());
  await page.evaluate(()=>restoreDemo());
  const reset=await page.evaluate(()=>({mode:dataMode,planMode,count:tx.length}));
  assert.equal(reset.mode,'demo');
  assert.equal(reset.planMode,'demo');
  assert(reset.count>100);
  await page.reload({waitUntil:'networkidle'});
  assert.equal(await page.evaluate(()=>dataMode),'demo','reset survives reload');
  for(const width of [390,768,1440]){
   await page.setViewportSize({width,height:844});
   const d=await page.evaluate(()=>({window:innerWidth,page:document.documentElement.scrollWidth,hasTitle:!!document.querySelector('h1')}));
   assert(d.hasTitle,'dashboard title visible at '+width);
   assert(d.page<=d.window+3,'horizontal document overflow at '+width+': '+JSON.stringify(d));
  }
  const finance=await page.evaluate(()=>{
   const make=(product,month,revenue,cost,qty,order,client='C')=>({product,month,date:'2026-0'+(month+1)+'-01',revenue,cost,qty,order,client,category:'Test',channel:'Web',type:'sale'});
   tx=[make('A',0,400,200,10,'1'),make('A',1,400,200,10,'2'),make('B',0,150,100,30,'3'),make('C',0,50,80,1,'4')];
   dataMode='import';refreshFilters();period.value='q1';abcMetric='revenue';
   const abc=abcRows(tx).map(x=>({name:x.name,abc:x.abc,xyz:x.xyz,cv:x.cv}));
   abcMetric='profit';const loss=abcRows(tx).find(x=>x.name==='C').abc;
   const rfm=clientSegments(tx).result[0];
   const plan=planSummary([{month:0,category:'Test',channel:'Web',plan:1000}],tx,'category')[0];
   const risks=productRiskRows(tx).find(x=>x.name==='C');
   const name="O'Connor";
   tx=[make(name,0,100,60,1,'5',name)];refreshFilters();section='ABC / XYZ';render();
   const row=[...document.querySelectorAll('tr[data-name]')].find(x=>x.dataset.name===name);
   const safe=!!row&&row.getAttribute('onclick')==='openABCRiskDetail(this.dataset.name)';
   if(row)row.click();
   return {abc,loss,days:rfm.days,orders:rfm.orders,plan,risks,safe};
  });
  assert.equal(finance.abc.find(x=>x.name==='A').abc,'A');
  assert.equal(finance.abc.find(x=>x.name==='B').abc,'B');
  assert.equal(finance.abc.find(x=>x.name==='C').abc,'C');
  assert.equal(finance.abc.find(x=>x.name==='B').xyz,'Z');
  assert(Math.abs(finance.abc.find(x=>x.name==='B').cv-Math.sqrt(2)*100)<1e-8);
  assert.equal(finance.loss,'Убыток');
  assert.equal(finance.days,58);
  assert.equal(finance.orders,4);
  assert.equal(finance.plan.gap,0);
  assert.equal(finance.plan.rate,100);
  assert.equal(finance.risks.loss,30);
  assert.equal(finance.risks.profit,-30);
  assert(finance.safe,'safe detail handler');
  console.log('PASS expanded ABC XYZ RFM period end, plan and profitability, safe detail handler');
  const security=await page.evaluate(()=>{
   const raw='=1+1', quoted='A;"B"\nC';
   return {formula:parseCSV('value\n'+csvCell(raw))[0].value,quoted:parseCSV('value\n'+csvCell(quoted))[0].value,negative:csvCell(-42)};
  });
  assert.deepEqual(security,{formula:"'=1+1",quoted:'A;"B"\nC',negative:'"-42"'});
  await page.evaluate(()=>{localStorage.setItem(PLAN_STORAGE_KEY,'{broken')});
  await page.reload({waitUntil:'networkidle'});
  assert.equal(await page.evaluate(()=>dataMode),'demo');
  const isolated=await browser.newPage();
  await isolated.goto('http://127.0.0.1:4173/');
  assert.equal(await isolated.evaluate(()=>dataMode),'demo');
  assert.equal(await isolated.evaluate(()=>localStorage.getItem(PLAN_STORAGE_KEY)),null);
  await isolated.close();
  for(const width of [390,768,1440]){
   await page.setViewportSize({width,height:900});
   const count=await page.locator('.nav').count();
   for(let i=0;i<count;i++){
    await page.locator('.nav').nth(i).click();
    const d=await page.evaluate(()=>({w:innerWidth,scroll:document.documentElement.scrollWidth,content:document.getElementById('content')?.textContent?.trim().length||0}));
    assert(d.content>0,'section content '+i);
    assert(d.scroll<=d.w+3,'section overflow '+i+' at '+width);
   }
  }
  console.log('PASS CSV export escaping, malformed storage, fresh browser context and all navigation sections');
  assert.deepEqual(external,[],'No external network requests');
  assert.deepEqual(errors,[],'No JavaScript page errors');
  console.log('PASS bundled SheetJS 0.20.3, XLSX import, CSV multiline, invalid date, required analytics, unknown type, duplicate, persisted plan/fact, independent math, reset, responsive 390/768/1440, offline network, JS errors');
 } finally {await browser.close()}
})().catch(e=>{console.error(e);process.exitCode=1});
