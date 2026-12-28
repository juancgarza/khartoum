'use strict';
const fs=require('node:fs'),{join}=require('node:path');
const {unzipSync,strFromU8}=require('fflate');
const script=fs.readFileSync(join(__dirname,'../ticket-sales.khm'),'utf8');
require('./harness.cjs')('Blood TABLE, structured FILL, metadata-only edits, safe rollback and XLSX',
async({p,run,assert,press,go,exportFile,openFile})=>{
  await p.waitForFunction(()=>window.khartoumReady);
  const reset=()=>run(()=>{
    loadBook(weekendWorkbook());undo.length=redo.length=0;updateUndo();
  });
  await reset();
  const input=fs.readFileSync(join(__dirname,'../ticket-sales.tsv'),'utf8').trimEnd();
  assert.equal(await run(()=>seq(8).map(y=>seq(5).map(x=>raw(x,y)).join('\t').trimEnd()).join('\n')),input);
  const state=()=>run(()=>[serializeBook(),undo.length,redo.length]);
  const initial=await state();
  await p.click('#macro');
  assert.equal(await p.inputValue('#macroName'),'Total weekend tickets');
  assert.equal((await p.inputValue('#code')).trim(),script.trim());await p.click('#previewMacro');
  assert.equal(await p.locator('#problem').innerText(),'');
  const preview=await p.locator('#macroPreview').innerText();
  assert.match(preview,/10 changed cells/);assert.match(preview,/1 new table/);
  assert.match(preview,/Tickets!A1:E8/);assert.deepEqual(await state(),initial);
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-macro-table.png'});
  await p.click('#confirm');
  const values=()=>run(()=>[valueAt(4,7),valueAt(8,1),valueAt(0,9),current().tables[0].name,
    current().tables[0].totals,current().tables[0].columns[4].formula]);
  assert.deepEqual(await values(),['2540','2540','All totals match','Sales',true,'=SUM([@[Friday]:[Sunday]])']);
  assert.equal((await state())[1],1);
  await press('Control+z');assert.equal((await state())[0],initial[0]);
  await press('Control+y');
  await go('B6');await p.keyboard.type('130');await press('Enter');
  assert.deepEqual((await values()).slice(0,3),['2560','2560','All totals match']);
  const excel=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(join(process.env.AUDIT_OUT,'MacroSales.xlsx'),excel);
  const parts=unzipSync(excel),table=strFromU8(parts['xl/tables/table1.xml']);
  assert.match(table,/name="Sales"/);assert.match(table,/calculatedColumnFormula/);
  assert.match(table,/totalsRowFormula|totalsRowFunction="sum"/);
  await openFile('Ticket sales.xlsx',excel);await p.waitForFunction(()=>book.name==='Ticket sales');
  assert.deepEqual((await values()).slice(0,5),['2560','2560','All totals match','Sales',true]);
  assert.equal(await run(()=>importChecks.get(book).changes),0);
  await reset();
  const before=await state();
  await run(()=>applyMacro('TABLE Sales A1:D7'));
  assert.deepEqual(await run(()=>[undo.length,current().tables.length,current().tables[0].range]),[1,1,[0,0,3,6]]);
  await press('Control+z');assert.equal((await state())[0],before[0]);
  const pristine=await state();
  for(const failing of [
    'TABLE A1 A1:D7','TABLE Sheet A1:C1','TABLE Wrong A1:D2 TOTALS','TABLE T A1:B60000',
    'TABLE Sales A1:E8 TOTALS\nTABLE Other A1:D7','TABLE Sales A1:D7\nASSERT A1 Missing',
    'SET C1 Friday\nTABLE Sales A1:D7','SET D1 =3\nTABLE Sales A1:D7',
    'TABLE Sales B2:E8','TABLE Sales A1:F7','TABLE R2C2 A1:D7'
  ]){
    await assert.rejects(run(script=>applyMacro(script),failing));
    assert.deepEqual(await state(),pristine);
  }
  await run(()=>{current().protection={sheet:true}});
  await assert.rejects(run(()=>applyMacro('TABLE Sales A1:D7')),/protect/i);
  await run(()=>{
    loadBook({name:'Forecast',sheets:[sheet('Quarters',[['Name','Q1','Q2','Total'],['Opera','12','14'],['Loft','15','16'],['Daily']])],index:0});
    applyMacro('LET last = 4\nTABLE  Tickets2027  A1:D'+'$'+'{last} TOTALS\nFILL D2:D3 =Tickets2027[@Q1]+[@Q2]+B2\n'+
      'SET D4 =SUBTOTAL(109,[Total])\nASSERT D2 38\nASSERT D3 46\nASSERT D4 84');
  });
  assert.equal(await run(()=>raw(3,2)),'=Tickets2027[@Q1]+[@Q2]+B3');
  await reset();
  await run(()=>applyMacro('CLONE Temp\nTABLE TempSales A1:D7\nUSE Base'));
  assert.deepEqual(await run(()=>[!!current().tables?.length,undo.length]),[false,0]);
},{offline:true});
