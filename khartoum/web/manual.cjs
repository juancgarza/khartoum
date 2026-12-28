'use strict';
const fs=require('node:fs'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Manual and partial calculation, sheet-only F9 and stale cells',async({p,run,assert,press,menu,go,exportFile,openFile})=>{
  const dlg=p.locator('dialog.calculation-panel'),choose=(label)=>dlg.getByLabel(label,{exact:true});
  const mode=async (v,save=true,marks=true)=>{
    await menu('Data','Calculation options…');
    await choose('Workbook calculation').selectOption(v);
    if(v!=='auto'){
      await choose('Recalculate before Excel export').setChecked(save);
      await choose('Mark values waiting for recalculation').setChecked(marks);
    }
    if(process.env.SHOTS&&v==='manual')await p.screenshot({path:'/tmp/kh-manual.png'});
    await dlg.locator('.primary').click();
  };
  const put=(x,y,v)=>run(([x,y,v])=>writeCells(()=>set(x,y,v)),[x,y,v]);
  const values=()=>run(()=>[valueAt(0,0),valueAt(1,0),valueAt(2,0),model.getCell(1,1,1)?.text]);
  const stale=()=>p.locator('#grid td.stale').count();
  await run(()=>{
    const s=sheet('Inputs',[['2','=A1*2','=B1*2','=300']]);
    loadBook({name:'Book',index:0,sheets:[s,sheet('Report',[['=Inputs!C1*2']])]});
  });
  await mode('manual');
  await put(0,0,'7');assert.deepEqual(await values(),['7','4','8','16']);
  assert.equal(await stale(),2);
  assert.match(await p.locator('#calculation').textContent(),/Calculate/);
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-stale.png'});
  await put(0,1,'=C1+B1');await put(1,1,'=FORMULATEXT(B1)');
  assert.deepEqual(await run(()=>[valueAt(0,1),valueAt(1,1)]),['12','=A1*2']);
  await press('Shift+F9');assert.deepEqual(await values(),['7','14','28','16']);
  assert.equal(await run(()=>valueAt(0,1)),'42');
  assert.equal(await stale(),0);
  assert.match(await p.locator('#calculation').textContent(),/Calculate/);
  await press('F9');assert.deepEqual(await values(),['7','14','28','56']);
  assert.equal(await p.locator('#calculation').textContent(),'Manual');
  await put(0,0,'9');assert.deepEqual(await values(),['9','14','28','56']);
  const manual=await exportFile('Excel workbook (.xlsx)');
  assert.deepEqual(await values(),['9','18','36','72']);
  const files=unzipSync(manual),wb=strFromU8(files['xl/workbook.xml']);
  assert.match(wb,/calcMode="manual"/);assert.match(wb,/calcOnSave="1"/);
  if(process.env.CALC_OUT)fs.writeFileSync(process.env.CALC_OUT+'/Manual.xlsx',manual);
  await openFile('Pending.xlsx',manual);await p.waitForFunction(()=>book.name==='Pending');
  assert.equal(await run(()=>book.calculation.mode),'manual');
  await mode('manual',false,false);
  await put(0,0,'11');assert.deepEqual(await values(),['11','18','36','72']);
  assert.equal(await stale(),0);
  const waiting=await run(()=>model.pendingCalculation.size);
  const pending=await exportFile('Excel workbook (.xlsx)');
  assert.match(strFromU8(unzipSync(pending)['xl/workbook.xml']),/calcOnSave="0"/);
  assert.deepEqual(await values(),['11','18','36','72']);
  await openFile('Uncalculated.xlsx',pending);await p.waitForFunction(()=>book.name==='Uncalculated');
  assert.deepEqual(await values(),['11','18','36','72']);
  assert.equal(await run(()=>model.pendingCalculation.size),waiting);
  await mode('auto');assert.deepEqual(await values(),['11','22','44','88']);

  await run(()=>{
    const s=sheet('Spilled',[['3','=SEQUENCE(A1)','','=SUM(B1#)','=VSTACK("a"&CHAR(9)&"b","last")']]);
    loadBook({name:'Arrays',index:0,sheets:[s]});
  });
  await mode('manual',false);
  await put(0,0,'4');
  await put(2,0,'=SUM(B1#)');
  assert.deepEqual(await run(()=>[valueAt(2,0),valueAt(3,0),valueAt(1,3),valueAt(4,0),valueAt(4,1)]),['6','6','','a\tb','last']);
  await run(()=>loadBook(JSON.parse(serializeBook())));
  assert.deepEqual(await run(()=>[valueAt(2,0),valueAt(3,0),valueAt(1,3)]),['6','6','']);
  const deferred=await exportFile('Excel workbook (.xlsx)');
  if(process.env.CALC_OUT)fs.writeFileSync(process.env.CALC_OUT+'/Deferred.xlsx',deferred);
  await openFile('Delayed.xlsx',deferred);await p.waitForFunction(()=>book.name==='Delayed');
  assert.deepEqual(await run(()=>[valueAt(2,0),valueAt(3,0),valueAt(1,3),valueAt(4,0),valueAt(4,1)]),['6','6','','a\tb','last']);
  await press('F9');
  assert.deepEqual(await run(()=>[valueAt(2,0),valueAt(3,0),valueAt(1,3)]),['10','10','4']);
  await run(()=>{
    const s=sheet('Trial',[['10','7','=A1*B1-5','5','7','10'],
      ['','','2','=TABLE($B$1,$A$1)'],['','','10'],['','','12'],['=D2+1']]);
    s.whatIf=[{range:[2,0,5,3],row:'B1',column:'A1'}];
    loadBook({name:'Plan',index:0,sheets:[s]});
  });
  await mode('autoNoTable',false);
  const table=()=>run(()=>[valueAt(2,0),valueAt(3,1),valueAt(5,3),valueAt(0,4)]);
  assert.deepEqual(await table(),['65','5','115','6']);
  await put(2,0,'=A1*B1-10');assert.deepEqual(await table(),['60','5','115','6']);
  assert.equal(await stale(),9);
  await openFile('Waiting.xlsx',await exportFile('Excel workbook (.xlsx)'));await p.waitForFunction(()=>book.name==='Waiting');
  assert.deepEqual(await table(),['60','5','115','6']);
  assert.equal(await stale(),9);
  await press('F9');assert.deepEqual(await table(),['60','0','110','1']);
  await put(3,0,'8');assert.deepEqual(await table(),['60','0','110','1']);
  await press('F9');assert.deepEqual(await table(),['60','6','110','7']);
  await go('A1');
  const partial=await exportFile('Excel workbook (.xlsx)');
  assert.match(strFromU8(unzipSync(partial)['xl/workbook.xml']),/calcMode="autoNoTable"/);
  if(process.env.CALC_OUT)fs.writeFileSync(process.env.CALC_OUT+'/Partial.xlsx',partial);
});
