const fs=require('node:fs');
require('./harness.cjs')('3-D worksheet ranges, live tab edits, formula picking and Excel',async({p,run,press,go,click,assert,exportFile,openFile})=>{
  await run(()=>loadBook({name:'Quarter',index:0,names:[{name:'Sales',formula:'Jan:Mar!$A$1:$A$2',scope:null}],sheets:[
    sheet('Report',[['=SUM(Sales)','=SHEETS(Sales)','=HSTACK(Jan:Mar!A1)'],['=SUM(Jan:Mar!A1)']]),
    sheet('Jan',[['2'],['3']]),sheet('Feb',[['5'],['7']]),sheet('Mar',[['11'],['13']]),sheet('Apr',[['17'],['19']])
  ]}));
  const state=()=>run(()=>[...seq(5).map(i=>valueAt(i,0)),valueAt(0,1)]);
  assert.deepEqual(await state(),['41','3','2','5','11','18']);
  assert.deepEqual(await run(()=>directReferences(raw(0,0),0,0,0).map(r=>r.i)),[1,2,3]);
  const tab=i=>p.locator('#tabs [data-sheet="'+i+'"]');
  await go('B2');await p.keyboard.type('=SUM(');await tab(1).click();
  await tab(3).click({modifiers:['Shift']});
  assert.equal(await p.locator('#tabs .span-tab').count(),3);
  await p.locator('#cell-A1').dragTo(p.locator('#cell-A2'));
  assert.equal(await p.inputValue('#formula'),'=SUM(Jan:Mar!A1:A2');
  await p.keyboard.type(')');await press('Enter');
  assert.equal(await run(()=>valueAt(1,1)),'41');
  assert.equal(await p.locator('#tabs .span-tab').count(),0);
  assert.deepEqual(await run(()=>[
    translated("=SUM('Q1:Q3'!$A1:B$3)",2,1),
    translated("=SUM('O''Neil':March!A1:A3)",1,1),
    translated('=SUM(Jan:Mar!B:B,Jan:Mar!$1:2)',1,1),
    renameReferences('=SUM(Jan:Mar!A1)&"Jan:Mar!B2"','Jan',"Jan's sales"),
    renameReferences('=SUM(Jan:Feb!A1)','Jan',null,['Jan','Feb']),
    adjustMovedEndpoint('=SUM(Jan:Mar!B1)',['Jan','Feb','Mar'],2,0)
  ]),["=SUM('Q1:Q3'!$A2:D$3)","=SUM('O''Neil':March!B2:B4)",'=SUM(Jan:Mar!C:C,Jan:Mar!$1:3)',
    '=SUM(\'Jan\'\'s sales:Mar\'!A1)&"Jan:Mar!B2"','=SUM(Feb!A1)','=SUM(Jan:Feb!B1)']);
  await run(()=>{switchTo(2);writeCells(()=>set(0,1,'9'));switchTo(0)});
  assert.equal(await run(()=>valueAt(1,1)),'43');
  await run(()=>moveSheet(4,2));
  assert.deepEqual(await state(),['79','4','2','17','5','35']);
  await run(()=>moveSheet(1,4));
  assert.deepEqual(await state(),['74','3','17','5','11','33']);
  assert.equal(await run(()=>raw(0,1)),'=SUM(Apr:Mar!A1)');
  await tab(1).click();await tab(1).click();await click('Rename');
  await p.fill('#entry',"Apr's sales");await p.click('#confirm');await tab(0).click();
  assert.equal(await run(()=>raw(0,1)),"=SUM('Apr''s sales:Mar'!A1)");
  assert.equal(await run(()=>book.names[0].formula),"'Apr''s sales:Mar'!$A$1:$A$2");
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/ThreeD.xlsx',bytes);
  await openFile('Spans.xlsx',bytes);await p.waitForFunction(()=>book.name==='Spans');
  assert.deepEqual(await state(),['74','3','17','5','11','33']);
  await tab(3).click();await tab(3).click();await click('Delete sheet');
  assert.equal(await run(()=>raw(0,1)),"=SUM('Apr''s sales:Feb'!A1)");
  assert.equal(await run(()=>valueAt(0,0)),'50');
  await tab(1).click();await tab(1).click();await click('Delete sheet');
  assert.equal(await run(()=>raw(0,1)),'=SUM(Feb!A1)');
  assert.equal(await run(()=>valueAt(0,0)),'14');
});
