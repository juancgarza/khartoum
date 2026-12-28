'use strict';
const Excel=require('exceljs'),fs=require('node:fs');
require('./harness.cjs')('Saved results, private report data, XLSX test copy, held values and circular inputs',
async({p,run,press,openFile,click,assert})=>{
  const check=p.getByRole('dialog',{name:'Excel compatibility'});
  const nav=async()=>{await p.click('#file');await click('Excel compatibility…')};
  const save=check.getByRole('button',{name:'Download tested XLSX'});
  const metrics=()=>check.locator('.office-metrics strong').allTextContents();
  const entry=()=>run(()=>[book._id,serializeBook(),undo.length,redo.length,$('address').value,model.pendingCalculation?.size]);
  const before=await entry();
  await nav();await save.waitFor();assert.equal((await metrics())[2],'0');
  await press('Escape');assert.deepEqual(await entry(),before);
  const wb=new Excel.Workbook(),tab=wb.addWorksheet("Gate's list"),hidden=wb.addWorksheet('Backstage',{state:'hidden'});
  tab.getCell('A1').value=5;
  const changes=[
    ['A2','A1*5',75],['A3','"Pass"','Test marker #1250'],['A4','1=1',false],
    ['A5','1/0',{error:'#DIV/0!'}],['A6','A1+2',7.000000001],['A7','A1*2',undefined],
    ['A8','A1*A1',25]
  ];
  for(const [key,formula,result] of changes)tab.getCell(key).value={formula,result};
  hidden.getCell('A1').value={formula:'"pending"',result:'old secret'};
  const bytes=await wb.xlsx.writeBuffer();
  await openFile('Race Day.xlsx',bytes);
  await p.waitForFunction(()=>book.name==='Race Day');
  const loaded=await entry();
  assert.doesNotMatch(loaded[1],/Test marker|old secret/);
  assert.deepEqual(await run(()=>{
    const {checked,matched,changes,hidden,missing,issues}=importChecks.get(book);
    return [checked,matched,changes,hidden,missing,issues.map(v=>v.cell)];
  }),[7,3,4,1,1,['A2','A3','A4']]);
  await p.click('#file');await click('Workbook import…');await click('Review saved results');
  assert.deepEqual(await metrics(),['8','3','4']);
  assert.doesNotMatch(await check.innerText(),/old secret/);
  await check.getByRole('button',{name:"Go to Gate's list!A2"}).click();
  assert.equal(await p.inputValue('#address'),'A2');assert.equal(await run(()=>valueAt(0,1)),'25');
  await nav();await save.waitFor();assert.deepEqual(await metrics(),['8','9','0']);
  const pending=p.waitForEvent('download');await save.click();
  const file=fs.readFileSync(await (await pending).path());
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Checked.xlsx',file);
  const out=new Excel.Workbook();await out.xlsx.load(file);
  assert.equal(out.worksheets[0].getCell('A2').result,25);
  assert.equal(out.worksheets[0].getCell('A3').result,'Pass');
  assert.equal(out.worksheets[1].state,'hidden');
  await click('At import');
  await p.setViewportSize({width:340,height:640});
  assert(await check.evaluate(e=>e.scrollWidth<=e.clientWidth+1));
  await click('Add report sheet');
  assert.deepEqual(await run(()=>[current().name,raw(1,1),valueAt(3,1),valueAt(4,1)]),['Compatibility','A2','75','25']);
  assert.doesNotMatch((await entry())[1],/old secret/);
  await press('Control+z');
  assert.equal((await entry())[1],loaded[1]);
  assert.equal(await run(()=>importChecks.get(book).changes),4);
  await p.setViewportSize({width:1180,height:850});
  for(const onSave of [false,true]){
    await run(onSave=>{
      loadBook({name:'Recalculate',sheets:[sheet('Inputs',[['1','=A1*2']])],index:0,
        calculation:{...calculationDefaults,mode:'manual',onSave}});
      writeCells(()=>set(0,0,'7'));
    },onSave);
    const initial=await entry();assert.equal(initial[5],1);
    const result=await run(()=>{
      const {bytes,report}=inspectExcelExport(),copy=fromExcel(bytes,'Test',true);
      return [report.held,report.changes,report.notes.length,incomingResults.get(copy).anchors[0][3],valueAt(1,0)];
    });
    assert.deepEqual(result,onSave?[0,0,1,'14','2']:[1,0,0,'2','2']);
    assert.deepEqual(await entry(),initial);
  }
  const loop=await run(()=>{
    loadBook({name:'Feedback',index:0,sheets:[sheet('One',[['=(A1+6)/2']])],calculation:{...calculationDefaults,iterate:true}});
    const bytes=excelBytes(),value=valueAt(0,0);
    loadBook(fromExcel(bytes,'Returned',true));
    return [importChecks.get(book).iteration,inspectExcelExport().report.iteration,+value];
  });
  assert.deepEqual(loop.slice(0,2),[1,1]);assert.ok(Math.abs(loop[2]-6)<.002);
},{offline:true});
