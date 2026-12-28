'use strict';
const fs=require('node:fs'),path=require('node:path'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Precision as displayed · preview, worker, edits, Undo, spills and Excel exports',
async({p,run,assert,go,menu,exportFile,openFile})=>{
  const dialog=p.locator('dialog.calculation-panel'),summary=dialog.locator('.precision-summary');
  const check=dialog.getByLabel('Set precision as displayed');
  const click=label=>dialog.getByRole('button',{name:label,exact:true}).click();
  const open=()=>menu('Data','Calculation options…');
  const preview=async()=>{
    await click('Preview changes');
    await dialog.locator('.precision-summary strong,[role=alert].problem:not(:empty)').first().waitFor();
    assert.equal(await dialog.locator('[role=alert].problem:not(:empty)').count(),0,await dialog.textContent());
  };
  const apply=async()=>{
    await click('Apply');
    assert.equal(await dialog.isVisible(),false,await p.locator('dialog[open] [role=alert]').allTextContents().then(a=>a.join(' ')));
  };
  const nums=(range,i=0)=>run(([range,i])=>range.split(' ').map(key=>{
    const [x,y]=position(key),c=model.getCell(i,y+1,x+1);
    return c?.type===1?+c.text:c?.text;
  }),[range,i]);
  const get=(bytes,key)=>strFromU8(unzipSync(bytes)['xl/'+key+'.xml']);
  const install=()=>run(()=>{
    const a=sheet('Sales',[
      ['1.235','1.235','=A1+B1','=1.235+1.235'],
      ['0.004','=1/A2','=IF(A2=0,11,12)','=A1*7213'],
      ['756019.137','105.357','=A3+B3']
    ]),b=sheet('Ledger',[['=Sales!C1*100','=NOW()']]),c=sheet('Private',[['=Sales!C1*501']]);
    a.widths={0:131,1:131,2:131,3:131};
    for(const key of ['A1','B1','C1','D1','A2','A3'])a.styles[key]={numFmt:'0.00'};
    a.styles.D2={numFmt:';;;'};a.hiddenRows=[2];c.hidden=true;
    loadBook({name:'Rounding',index:0,sheets:[a,b,c]});
  });
  await install();
  const stamp=await nums('B1',1);
  await open();await check.check();
  assert.match(await dialog.textContent(),/Excel export drops/);
  await preview();
  assert.match(await summary.innerText(),/3 inputs and 4 results change/);
  assert.match(await summary.innerText(),/1 new error/);
  const text=await summary.textContent();
  assert.doesNotMatch(text,/756019|Private|Sales!A3|Sales!D2|Ledger!B1/);
  assert.match(text,/Sales!C12\.472\.48/);
  assert.deepEqual(await nums('A1 B1 C1 D1 A2 B2 C2'),[1.235,1.235,2.47,2.47,.004,250,12]);
  for(const width of [320,390,1320]){
    await p.setViewportSize({width,height:884});
    if(process.env.SHOTS)await p.screenshot({path:path.join(process.env.AUDIT_OUT||'/tmp','precision-'+width+'.png')});
    assert(await dialog.evaluate(el=>el.scrollWidth<=el.clientWidth+1&&el.getBoundingClientRect().width<=innerWidth));
  }
  await click('Cancel');
  assert.equal(await run(()=>!!book.calculation?.precisionAsDisplayed),false);
  await open();await check.check();await preview();
  await check.uncheck();assert.equal(await summary.textContent(),'');
  await check.check();await preview();await apply();
  assert.equal(await p.locator('#calculation').innerText(),'As displayed');
  assert.deepEqual(await nums('A1 B1 C1 D1 A2 B2 C2'),[1.24,1.24,2.48,2.47,0,'#DIV/0!',11]);
  assert.deepEqual(await nums('A1 B1',1),[248,...stamp]);
  await p.click('#undo');
  assert.deepEqual(await nums('A1 C1 B2'),[1.235,2.47,250]);
  await p.click('#redo');
  assert.deepEqual(await nums('A1 C1 B2'),[1.24,2.48,'#DIV/0!']);
  await p.click('#calculation');await check.uncheck();await preview();
  assert.match(await summary.textContent(),/Sales!C12\.482\.47/);await click('Cancel');
  await go('A1');await run(()=>applyNumberFormat('number','0.0'));
  assert.deepEqual(await nums('A1 C1'),[1.2,2.44]);
  await run(()=>writeCells(()=>set(0,0,'1.256')));
  assert.deepEqual(await nums('A1 C1'),[1.3,2.54]);
  await p.click('#undo');await p.click('#undo');
  assert.deepEqual(await nums('A1 C1'),[1.24,2.48]);
  const backup=await exportFile('Khartoum workbook'),native=JSON.parse(backup);
  assert.equal(native.sheets[0].rows[0][0],'1.235');
  assert.equal(native.calculation.precisionAsDisplayed,true);
  const file=await exportFile('Excel workbook (.xlsx)');
  assert.match(get(file,'workbook'),/fullPrecision="0"/);
  assert.match(get(file,'worksheets/sheet1'),/<c r="A1"[^>]*><v>1\.24<\/v>/);
  assert.match(get(file,'worksheets/sheet1'),/<f>A1\+B1<\/f><v>2\.48<\/v>/);
  const flat=await exportFile('Excel values only (.xlsx)');
  assert.doesNotMatch(get(flat,'workbook'),/fullPrecision="0"/);
  assert.doesNotMatch(get(flat,'worksheets/sheet1'),/<f[ >]/);
  assert.match(get(flat,'worksheets/sheet1'),/<c r="C1"[^>]*><v>2\.48<\/v>/);
  if(process.env.PRECISION_XLSX)fs.writeFileSync(process.env.PRECISION_XLSX,file);
  await openFile('Rounded.xlsx',file);
  await p.waitForFunction(()=>book.name==='Rounded');
  assert.equal(await run(()=>book.calculation.precisionAsDisplayed),true);
  assert.equal(await run(()=>raw(0,0)),'1.24');
  assert.deepEqual(await nums('A1 C1 D1'),[1.24,2.48,2.47]);
  await run(data=>loadBook(JSON.parse(data)),backup.toString());
  await p.click('#calculation');await check.uncheck();await apply();
  assert.deepEqual(await nums('A1 C1 B2'),[1.235,2.47,250]);
  await run(()=>{
    const s=sheet('Bands',[['=SEQUENCE(2,2,1.2345,1)','','=SUM(A1#)','=SUM(A1:B2)'],[],['0.1234567','0.1234567']]);
    s.columnStyles={0:{numFmt:'0.0'},1:{numFmt:'0.00'}};
    s.rowStyles={1:{numFmt:'0'}};
    s.styles={B2:{numFmt:'General'},A3:{format:'percent'},B3:{format:'percent',decimals:1}};
    loadBook({name:'Spills',index:0,sheets:[s],calculation:{...calculationDefaults,precisionAsDisplayed:true}});
  });
  const expected=[1.2,2.23,3,4.2345,10.6645,10.6645,.12346,.123];
  assert.deepEqual(await nums('A1 B1 A2 B2 C1 D1 A3 B3'),expected);
  const bands=await exportFile('Excel workbook (.xlsx)');
  assert.match(get(bands,'styles'),/0\.###%/);
  await openFile('Bands.xlsx',bands);await p.waitForFunction(()=>book.name==='Bands');
  assert.deepEqual(await nums('A1 B1 A2 B2 C1 D1 A3 B3'),expected);
  await p.click('#calculation');await dialog.getByLabel('Workbook calculation').selectOption('manual');await apply();
  assert.equal(await run(()=>book.calculation.precisionAsDisplayed),true);
  await run(()=>writeCells(()=>set(0,2,'0.98765432')));
  assert.deepEqual(await nums('A3'),[.98765]);
  await run(()=>recalculateWorkbook());
  assert.deepEqual(await nums('A3'),[.98765]);
},{offline:true});
