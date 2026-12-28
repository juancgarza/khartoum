// A portable subset of the browser suite. No PDF, DevTools, network service
// or browser-specific UI is needed. Pass one or more engine names to narrow it.
'use strict';
const {chromium,firefox,webkit}=require('playwright-core');
const {pathToFileURL}=require('node:url');
const path=require('node:path'),assert=require('node:assert/strict');
const browsers={chromium,firefox,webkit};
const executable={chromium:process.env.CHROME,firefox:process.env.FIREFOX,webkit:process.env.WEBKIT};
const file=pathToFileURL(path.resolve(__dirname,process.env.KH_TEST_HTML||'../Khartoum.html')).href;
async function run(name){
  const browser=await browsers[name].launch({executablePath:executable[name]});
  const errors=[],requests=[];
  try{
    // WebKit's offline switch rejects even local file: URLs. Block HTTP(S)
    // explicitly on all three engines and fail the test on any attempt.
    const page=await browser.newPage({offline:name!=='webkit',viewport:{width:1280,height:860}});
    await page.context().route(/^https?:/i,route=>{requests.push(route.request().url().slice(0,70));return route.abort()});
    page.setDefaultTimeout(25000);
    page.on('pageerror',e=>errors.push(e.message));
    const key=k=>page.keyboard.press(k);
    const go=async a=>{await page.fill('#address',a);await key('Enter')};
    const values=addresses=>page.evaluate(keys=>keys.map(k=>valueAt(...position(k))),addresses.split(' '));
    const type=async (a,text)=>{await go(a);await page.keyboard.type(text);await key('Enter')};
    await page.goto(file,{timeout:60000});
    await page.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
    assert.deepEqual(await values('D2 D10'),['1800','4280']);
    await type('D2','2500');assert.deepEqual(await values('D2 D10'),['2500','4980']);
    await key('Control+z');assert.deepEqual(await values('D2 D10'),['1800','4280']);
    await page.click('#file');
    await page.getByText('Example gallery…',{exact:true}).click();
    const gallery=page.getByRole('dialog',{name:'Example gallery'});
    await gallery.getByRole('tab',{name:'Weekend'}).click();
    await gallery.getByRole('button',{name:'Open example'}).click();
    await gallery.waitFor({state:'hidden'});
    assert.equal(await page.inputValue('#address'),'B2:E8');
    await key('Alt+=');
    assert.deepEqual(await values('B8 C8 D8 E8 A10'),['790','1055','695','2540','All totals match']);
    await type('B6','130');
    assert.deepEqual(await values('C6 E8'),['145','2560']);
    await key('Control+z');await key('Control+z');
    await go('A1:D7');
    assert.equal(await page.locator('#stats [data-metric="sum"] strong').textContent(),'2,540');
    await page.getByRole('button',{name:'Status bar options'}).click();
    const status=page.getByRole('dialog',{name:'Status bar',exact:true});
    assert.equal(await status.locator('[data-metric="numbers"] strong').textContent(),'18');
    await status.getByText('Cancel',{exact:true}).click();
    await status.waitFor({state:'hidden'});
    await key('Control+q');
    const panel=page.getByRole('dialog',{name:'Quick Analysis'});
    await panel.getByRole('tab',{name:'Tables'}).click();
    await panel.getByRole('button',{name:'PivotTable',exact:true}).click();
    await panel.getByLabel('Values',{exact:true}).selectOption('2');
    await panel.locator('.primary').click();await panel.waitFor({state:'hidden'});
    assert.deepEqual(await values('A2 B2 A3 B3 B6'),['Opera','395','Regal','390','1055']);
    await go('A1');await page.click('#pivotFields');
    const fields=page.locator('#pivotFieldList');
    await fields.getByRole('checkbox',{name:'Friday',exact:true}).check();
    assert.deepEqual(await values('B6 C6'),['1055','790']);
    await fields.getByRole('button',{name:'∑ Values'}).click();
    await page.locator('#menu').getByText('Move to Rows',{exact:true}).click();
    assert.deepEqual(await values('C10 C11'),['1055','790']);
    await fields.getByRole('button',{name:'Close PivotTable Fields'}).click();
    console.log(name,browser.version(),'worksheet editing, undo, AutoSum and PivotTable Fields passed.');
    await page.click('#file');
    await page.getByText('Open workbook…',{exact:true}).click();
    await page.setInputFiles('#upload',path.resolve(__dirname,'../examples/Playbill.xlsx'));
    await page.waitForFunction(()=>book.sheets[0].name==='Quarter');
    const [initial,changed,back,differences,afterReopen]=await page.evaluate(()=>{
      const start=importChecks.get(book),initial=+valueAt(0,2);
      const copy=inspectExcelExport();
      loadBook(fromExcel(copy.bytes,'Reopened',true));
      const back=+valueAt(0,2);
      const audit=importChecks.get(book);
      return [initial,start.changes,back,copy.report.changes,audit.changes];
    });
    assert(Math.abs(initial-925168.64)<1e-6&&back===initial);
    assert.deepEqual([changed,differences,afterReopen],[0,0,0]);
    const selections=await page.evaluate(()=>{
      loadBook({name:'Selections',index:0,sheets:[sheet('Tickets',[
        ['KH-11','12','Balcony','=VLOOKUP({"KH-42";"KH-11"},A1:C3,{3,2},FALSE)'],
        ['KH-42','25','Ground'],
        ['kh-12','10','Balcony','=XLOOKUP("^KH-",A1:A3,B1:B3,"",3,-1)'],
        ['=SWITCH(B1:B3,12,"A",25,"B","C")','=SUM(IF(B1:B3>11,B1:B3))']
      ])]});
      const read=()=>['D1','E1','D2','E2','D3','A4','A5','A6','B4'].map(address=>valueAt(...position(address)));
      const start=read();
      loadBook(fromExcel(excelBytes(),'Reopened'));
      return [start,read()];
    });
    const picks=['Ground','25','Balcony','12','25','A','B','C','37'];
    assert.deepEqual(selections,[picks,picks]);
    await page.evaluate(()=>{loadBook(weekendWorkbook());goTo('G6');toggleSplit()});
    await page.locator('[data-pane="bottomLeft"] tr[data-y="5"] td[data-x="1"]').click();
    assert.equal(await page.inputValue('#address'),'B6');
    await key('1');await key('3');await key('0');await key('Enter');
    assert.equal(await page.locator('[data-pane="topRight"] tr[data-y="1"] td[data-x="8"]').textContent(),'2,560');
    await page.evaluate(()=>document.querySelector('[data-pane="topRight"]').scrollTo(530,162));
    await page.waitForFunction(()=>document.querySelector('[data-pane="bottomRight"]').scrollLeft===530);
    const [groups,split,backSplit]=await page.evaluate(()=>{
      const groups=Object.fromEntries(splitState.all.map(({port,name})=>[name,[port.scrollLeft,port.scrollTop]]));
      const before=structuredClone(current().split);
      loadBook(fromExcel(excelBytes(),'Split'));
      return [groups,before,current().split];
    });
    assert.deepEqual(groups,{topLeft:[0,162],topRight:[530,162],bottomLeft:[0,203],bottomRight:[530,203]});
    assert.deepEqual(backSplit,split);
    await page.evaluate(()=>{loadBook(matineeWorkbook());select(1,4)});
    await go('Orders!C3');await page.evaluate(()=>columnProfilePanel());
    const profile=page.locator('.column-profile[open]');
    assert.equal(await profile.locator('h3').innerText(),'Seats');
    assert.equal(await profile.locator('.cp-stats dd').nth(2).innerText(),'95');
    await profile.locator('.cp-item').filter({hasText:'Section'}).click();
    await profile.locator('.cp-freq').first().click();
    assert.equal(await page.inputValue('#address'),'B3');
    await go('C3');await page.evaluate(()=>analyzeDataPanel());
    const analyze=page.locator('.analyze-data[open]'),ask=analyze.getByLabel('Ask about the data');
    assert.equal(await analyze.locator('.ad-total').innerText(),'95');
    await ask.fill('Which Section had the highest Gross?');await ask.press('Enter');
    assert.equal(await analyze.locator('.ad-total').innerText(),'$2,358');
    await analyze.getByRole('button',{name:'Show rows for Stalls · $1,050'}).click();
    await analyze.getByRole('button',{name:'E4',exact:true}).click();
    assert.equal(await page.inputValue('#address'),'E4');
    await go('C3');await page.evaluate(()=>agentWorkbench('recipes'));
    const agent=page.locator('.agent-workbench[open]');
    await agent.getByRole('button',{name:'Add step',exact:true}).click();
    await agent.getByRole('button',{name:'Run recipe',exact:true}).click();
    await agent.getByRole('button',{name:'Save results',exact:true}).waitFor();
    assert.match(await agent.getByRole('table',{name:/Read cells/}).innerText(),/Orders!C3/);
    await agent.getByRole('button',{name:'Goal Seek',exact:true}).click();
    for(const [name,text] of [['Change input','C3'],['Formula cell','E3'],['Target value','120'],['Also watch (optional)','']])
      await agent.getByLabel(name,{exact:true}).fill(text);
    await agent.getByRole('button',{name:'Find input'}).click();
    assert.deepEqual(await values('C3 E3'),['2','48']);
    await agent.getByRole('button',{name:'Apply 1 input'}).click();
    await agent.waitFor({state:'detached'});assert.deepEqual(await values('C3 E3'),['5','120']);
    await key('Control+z');assert.deepEqual(await values('C3 E3'),['2','48']);
    await go('C3');await page.evaluate(()=>dataForm());
    const record=page.locator('.data-form[open]'),seats=record.getByLabel('Seats',{exact:true});
    assert.equal(await seats.inputValue(),'2');
    await seats.fill('5');await record.getByText('Calculated fields show a preview.').waitFor();
    assert.match(await record.getByLabel('Gross',{exact:true}).inputValue(),/120/);
    assert.deepEqual(await values('C3 E3'),['2','48']);
    await key('Enter');await record.getByRole('button',{name:'Close',exact:true}).click();
    await record.waitFor({state:'detached'});assert.deepEqual(await values('C3 E3'),['5','120']);
    await go('Matinee!B5');await key('Control+Alt+F5');
    await page.waitForFunction(()=>!refreshingQueries&&valueAt(7,10)==='UP TO DATE');
    assert.deepEqual(await values('C5 E5'),['98','2430']);
    await page.evaluate(()=>{loadBook(matineeWorkbook());select(1,4)});
    await type('B5','4');await key('Control+Alt+F5');
    await page.waitForFunction(()=>!refreshingQueries&&valueAt(7,10)==='UP TO DATE');
    assert.deepEqual(await values('C5 E5 E14'),['74','1878','28']);
    await go('A21');await key('Shift+F3');await page.fill('#functionQuery','SUM');await key('Enter');
    const form=page.locator('.argument-panel[open]');
    await form.getByRole('button',{name:'Select range for number1'}).click();
    const picker=page.locator('.argument-range[open]');
    await picker.getByLabel('Worksheet',{exact:true}).selectOption('2');
    await picker.getByLabel('A1 range').fill('E2:E8');
    await picker.getByRole('button',{name:'Use range'}).click();await picker.waitFor({state:'detached'});
    await page.waitForFunction(()=>document.querySelector('.arg-result b')?.textContent==='1878');
    await form.locator('.primary').click();await form.waitFor({state:'detached'});
    assert.deepEqual(await values('A21'),['1878']);
    const pasted=await page.evaluate(()=>{
      loadBook({name:'Receipts',index:0,sheets:[sheet('Walk up')]});
      select(1,2);
      const html='<table><tr><th colspan=3>Walk up</th></tr><tr>'+
        '<td x:str>00042</td><td sdval="0.1734" sdnum="1033;0;0.00%">17.34%</td>'+
        '<td data-sheets-formula="=RC[-1]*100" x:num="17.34">17.34</td></tr></table>';
      clipboard=readClipboardTable(html);
      pasteCells();clipboardFormulaDialog(clipboard);
      return [raw(1,3),numberAt(2,3),styleAt(2,3).numFmt,raw(3,3),current().merges];
    });
    assert.deepEqual(pasted,["'00042",.1734,'0.00%','17.34',[[1,2,3,2]]]);
    await page.locator('.clipboard-list input').check();await page.getByRole('button',{name:'Apply selected',exact:true}).click();
    await page.locator('.clipboard-formulas').waitFor({state:'detached'});
    assert.deepEqual(await page.evaluate(()=>[raw(3,3),valueAt(3,3)]),['=C4*100','17.34']);
    await page.evaluate(()=>{select(5,1);formulaLanguagePanel()});
    const locale=page.getByRole('dialog',{name:'Formula language'});
    await locale.getByLabel('Function names').selectOption('es');
    await locale.getByLabel('Formula separators').selectOption('decimalComma');
    await locale.getByRole('button',{name:'Apply settings'}).click();
    await locale.waitFor({state:'hidden'});
    await type('F2','=SUMA(1,25;2,5)');
    await type('F3','=BUSCARX(2;{1;2};{0;3,75})');
    await type('F4','=FORMULATEXT(F2)');
    assert.deepEqual(await values('F2 F3 F4'),['3.75','3.75','=SUMA(1,25;2,5)']);
    assert.deepEqual(await page.evaluate(()=>[raw(5,1),raw(5,2)]),['=SUM(1.25,2.5)','=XLOOKUP(2,{1;2},{0;3.75})']);
    await page.evaluate(()=>transformEditor({from:'combine'}));
    const nav=page.locator('.query-navigator[open]');
    await nav.getByLabel('Choose files',{exact:true}).setInputFiles([
      {name:'May.csv',mimeType:'text/csv',buffer:Buffer.from('Code,Total\n004,25')},
      {name:'June.csv',mimeType:'text/csv',buffer:Buffer.from('Total,Code\n80,007')}
    ]);
    await nav.locator('.file-sample').waitFor();
    assert.deepEqual(await nav.locator('.file-sample tbody td').allTextContents(),['May.csv','004','25','June.csv','007','80']);
    await nav.getByRole('button',{name:'Use source',exact:true}).click();
    const get=page.locator('.transform-editor[open]');
    await get.getByLabel('Query name',{exact:true}).fill('Combined');
    await get.getByRole('button',{name:'Load',exact:true}).click();
    await page.waitForFunction(()=>current().name==='Combined');
    assert.deepEqual(await values('A2 B2 C2 A3 B3 C3'),['May.csv','004','25','June.csv','007','80']);
    await page.evaluate(()=>loanPlanner());
    const planner=page.getByRole('dialog',{name:'Loan planner',exact:true});
    await planner.getByLabel('Start date').fill('2027-01-31');
    await planner.getByLabel('Extra per month ($)').fill('250');
    assert.equal(await planner.locator('.loan-payment').textContent(),'$541.02');
    assert.equal(await planner.locator('dd').last().textContent(),'Apr 30, 2030');
    await planner.getByLabel('Destination').selectOption('new');
    await planner.getByRole('button',{name:'Create workbook'}).click();
    await planner.waitFor({state:'hidden'});
    assert.deepEqual(await values('I13 H19'),['39','TOTALS MATCH']);
    await page.evaluate(()=>openNavigation());
    const findObject=page.getByRole('searchbox',{name:'Search sheets and objects'});
    await findObject.fill('loan_residual');await key('ArrowDown');await key('Enter');
    assert.deepEqual(await page.evaluate(()=>[current().name,$('address').value]),['Equipment','C4']);
    await findObject.fill('Loan_Extra');await key('Enter');
    assert.deepEqual(await page.evaluate(()=>[current().name,$('address').value]),['Plan','G5']);
    await page.getByRole('button',{name:'Close Navigation'}).click();
    const linked=await page.evaluate(()=>{
      const tab=sheet('Balances',[]);
      for(let y=0;y<4000;y++)put(tab,0,y,'=IF(TRUE,A'+(y+2)+'+1,1/0)');
      put(tab,0,4000,'9');loadBook({name:'Forward chain',index:0,sheets:[tab]});
      const first=valueAt(0,0);writeCells(()=>set(0,4000,'2'));
      return [first,valueAt(0,0)];
    });
    assert.deepEqual(linked,['4009','4002']);
    const results=await page.evaluate(()=>{
      const call=n=>'='+'IF(TRUE,'.repeat(n)+'2'+')'.repeat(n);
      loadBook({name:'Nesting',index:0,sheets:[sheet('Sheet 1',[[call(64),call(150),'7','=C1*6']])]});
      writeCells(()=>set(2,0,'9'));
      return seq(4).map(x=>valueAt(x,0));
    });
    assert.deepEqual(results,['2','#DEPTH!','9','54']);
    assert.deepEqual(errors,[]);assert.deepEqual(requests,[]);
    console.log(name,browser.version(),'Playbill, Matinee order forms, column profiles, grouped questions, agent previews and undo, loan planning, long cell chains, Navigation, guided and localized formulas, Combine Files, clipboard tables, lookup and array formulas, split panes, XLSX export, reopen and recovery after a depth error passed.');
  }finally{await browser.close()}
}
(async()=>{
  const selected=process.argv.slice(2);
  for(const name of selected.length?selected:Object.keys(browsers)){
    assert(Object.hasOwn(browsers,name),'Use chromium, firefox or webkit.');
    await run(name);
  }
})().catch(e=>{console.error(e);process.exitCode=1});
