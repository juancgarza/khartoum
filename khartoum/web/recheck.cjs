'use strict';
const Excel=require('exceljs');
require('./harness.cjs')('Recheck Excel results after edits, regional previews, hidden cells, manual calculation and relinking',
async({p,run,press,openFile,click,go,assert})=>{
  const shot=async tag=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-recheck-'+tag+'.png'})};
  const report=p.getByRole('dialog',{name:'Excel compatibility'});
  const dates=p.getByRole('dialog',{name:'Date & region'});
  const button=name=>report.getByRole('button',{name,exact:true});
  const current=async()=>{
    await p.click('#file');await click('Workbook import…');await click('Review saved results');
    await button('Recheck').click();
  };
  const stats=()=>report.locator('.office-metrics strong').allTextContents();
  const state=()=>run(()=>[serializeBook(),undo.length,redo.length,model.pendingCalculation?.size,$('address').value,valueAt(1,1)]);
  const wb=new Excel.Workbook(),s=wb.addWorksheet('Returns'),back=wb.addWorksheet('Notes',{state:'hidden'});
  s.addRow(['Activity','Result']);
  for(const [name,formula,result] of [
    ['Month','MONTH(DATEVALUE("03/08/2025"))',8],['Name','TEXT(DATE(2025,1,2),"mmmm")','enero'],
    ['Stand','"Paddock "', 'Paddock'],['Receipts','20*10',200],['Seats','100/2',50],
    ['Missing','1/0',{error:'#N/A'}],['Fee','8+4','12']
  ])s.addRow([name,{formula,result}]);
  back.getCell('A1').value={formula:'"hidden"',result:'do not print'};
  await openFile('Box.xlsx',await wb.xlsx.writeBuffer());
  await p.waitForFunction(()=>book.name==='Box');
  const initial=await state();
  await current();
  assert.deepEqual(await stats(),['7','2','5']);
  assert.match(await report.innerText(),/1 result differs only in trailing spaces/);
  assert.deepEqual(await report.locator('tbody td:nth-child(2)').allTextContents(),['Value','Text','Trailing spaces','Error','Type']);
  assert.doesNotMatch(await report.innerText(),/do not print/);await shot('before');
  const options=async()=>{
    await button('Date & region…').click();
    await dates.getByLabel('Text date order').selectOption('DMY');
    await dates.getByLabel('Calendar language').selectOption('es');
    await dates.getByRole('button',{name:'Preview matches'}).click();
    await dates.getByText(/2 of 7 match now. 4 of 7 match in the preview/).waitFor();
    assert.deepEqual(await state(),initial);
  };
  await options();await shot('preview');await press('Escape');
  assert.deepEqual(await state(),initial);
  await current();await options();await dates.getByRole('button',{name:'Recalculate'}).click();
  await report.waitFor();assert.deepEqual(await stats(),['7','4','3']);
  assert.match(await report.innerText(),/2 newly matching/);
  await button('At import').click();
  assert.deepEqual(await stats(),['8','2','6']);
  await button('Recheck').click();await shot('after');
  await p.setViewportSize({width:320,height:640});
  assert(await report.evaluate(e=>e.scrollWidth<=e.clientWidth+1));
  const list=report.locator('.office-list');
  const ordered=()=>report.locator('.office-view').evaluate(el=>Array.from(el.children)
    .filter(e=>e.getBoundingClientRect().height>0).every((e,i,all)=>!i||e.getBoundingClientRect().top>=all[i-1].getBoundingClientRect().bottom-1));
  assert(await ordered());
  assert.equal(await list.locator('.end-spaces').innerText(),'·');
  await shot('phone');
  await report.locator('.office-view').evaluate(el=>el.scrollTop=el.scrollHeight);
  assert(await ordered());await shot('details');await press('Escape');
  await p.setViewportSize({width:1180,height:850});await press('Control+z');
  assert.equal((await state())[0],initial[0]);
  await go('B5');await p.keyboard.type('200');await press('Enter');
  await current();
  assert.deepEqual(await stats(),['7','1','6']);
  assert.match(await report.innerText(),/1 newly different/);
  assert.match(await report.innerText(),/Formula lost/);
  await button('Add report sheet').click();
  assert.deepEqual(await run(()=>[current().name,raw(3,0),raw(4,0)]),['Compatibility','Saved','Current']);
  assert.doesNotMatch((await state())[0],/do not print/);
  await press('Control+z');await press('Control+z');
  assert.equal((await state())[0],initial[0]);
  const visibility=await run(()=>{
    const original=importChecks.get(book);
    book.sheets[1].hidden=false;book.sheets.reverse();book.index=1;compute();
    const moved=recheckImport();
    current().protection={sheet:true};
    current().styles.B3={hideFormula:true};
    const hidden=recheckImport(),past=visibleImportReport(original);
    current().name='Renamed';
    const gone=recheckImport();
    return [moved.checked,moved.matched,hidden.checked,hidden.unavailable,past.removed,gone.checked,gone.unavailable,
      JSON.stringify([hidden,past,moved,gone]).includes('do not print')];
  });
  assert.deepEqual(visibility,[7,2,6,1,1,0,7,false]);
  const deferred=await run(()=>{
    loadBook({name:'Manual',index:0,calculation:{...calculationDefaults,mode:'manual',onSave:false},sheets:[sheet('Sale',[['7','=A1*2']])]});
    loadBook(fromExcel(excelBytes(),'Reopened',true));
    writeCells(()=>set(0,0,'8'));
    const raw=serializeBook(),before=recheckImport(),after=previewExcelSettings({dateOrder:'DMY'});
    return [before.held,before.checked,after.checked,after.regressed,raw===serializeBook(),recheckImport().held];
  });
  assert.deepEqual(deferred,[1,0,1,1,true,1]);
  const ext=new Excel.Workbook(),a=ext.addWorksheet('Seats'),b=ext.addWorksheet('Source');
  a.getCell('A1').value={formula:"'[1]Sales'!B1+1",result:31};b.getCell('B1').value=30;
  await openFile('External.xlsx',await ext.xlsx.writeBuffer());
  await p.waitForFunction(()=>book.name==='External');
  await current();assert.deepEqual(await stats(),['1','0','1']);
  await button('Workbook links…').click();
  await p.getByLabel('Local source').selectOption({label:'Source'});
  await p.locator('.link-panel .primary').click();
  await current();assert.deepEqual(await stats(),['1','1','0']);
  assert.match(await report.innerText(),/1 newly matching/);
  await press('Escape');await press('Control+z');
  await current();assert.deepEqual(await stats(),['1','0','1']);
},{offline:true});
