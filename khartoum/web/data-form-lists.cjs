'use strict';
const fs=require('node:fs');
require('./harness.cjs')('Data form plain lists, references, empty tables and protected sheets',
async({run,p,press,assert,go,menu,exportFile,openFile})=>{
  const dialog=p.getByRole('dialog',{name:'Data form',exact:true});
  const field=name=>dialog.getByLabel(name,{exact:true});
  const button=name=>dialog.getByRole('button',{name,exact:true});
  const click=label=>button(label).click();
  const drop=async()=>{
    await click('Delete');
    await p.getByRole('dialog',{name:'Delete this record?'}).getByRole('button',{name:'Delete record'}).click();
  };
  const shot=async label=>{if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:process.env.AUDIT_OUT+'/'+label+'.png'})};
  const snapshot=()=>run(()=>[serializeBook(),undo.length]);
  const open=async addr=>{await go(addr);await menu('Data','Data form…');await dialog.waitFor()};
  const criteria=async(name,condition)=>{
    await click('Criteria');await field(name).fill(condition);await press('Enter');
  };
  const status=()=>dialog.getByRole('alert').textContent();
  const size=()=>field('Record number').getAttribute('max');
  const preview=()=>dialog.getByText('Calculated fields show a preview.',{exact:true}).waitFor({timeout:5000});
  const source=()=>run(()=>[raw(1,2),raw(4,2),raw(4,3),raw(4,4),raw(4,5),raw(4,6),raw(6,3),
    book.sheets[1].rows[0],current().notes,current().validations?.[0].range]);
  await run(()=>{
    const s=sheet('Ledger',[[],['','Name','Qty','Price','Net','Date'],
      ['','Am?lia','2','6','=C3*D3','45001'],['','Jo','4','8','=C4*D4','45002'],
      ['','Emilie','3','7','=C5*D5','45003']]);
    s.notes={C4:'Check the quantity.'};
    for(let y=2;y<=4;y++)s.styles[ref(5,y)]={format:'date'};
    s.validations=[{range:[2,2,2,4],kind:'whole',op:'between',first:1,second:10,allowBlank:false,message:'Check the count.'}];
    put(s,4,6,'Reserved');
    loadBook({name:'FormLists',index:0,sheets:[s,sheet('Report',[['=Ledger!B3','=Ledger!C4','=SUM(Ledger!E3:E5)','=Ledger!E7']])]});
  });
  await open('B4');assert.equal(await size(),'3');
  const before=await snapshot();
  await criteria('Name','AM~?');
  assert.equal(await field('Name').inputValue(),'Am?lia');assert.equal(await size(),'1');
  await click('Clear criteria');
  await criteria('Date','>=2023-03-17');assert.equal(await size(),'2');
  await click('Clear criteria');
  await field('Record number').fill('3');await press('Enter');
  assert.equal(await field('Name').inputValue(),'Emilie');
  await field('Record number').fill('4');await press('Enter');assert.match(await status(),/1 to 3/);
  assert.deepEqual(await snapshot(),before);
  await click('New');await field('Name').fill('=RAND()');await press('Escape');
  await p.getByRole('dialog',{name:'Discard changes?'}).getByRole('button',{name:'Cancel'}).click();
  assert.equal(await field('Name').inputValue(),'=RAND()');
  await field('Qty').fill('1');await field('Price').fill('9');await preview();
  assert.equal(await field('Net').inputValue(),'9');
  await press('Enter');await dialog.getByText('Added row 6.').waitFor();
  assert.deepEqual(await run(()=>[raw(1,5),valueAt(1,5),raw(4,5),valueAt(4,5)]),["'=RAND()",'=RAND()','=C6*D6','9']);
  const added=await snapshot();
  await field('Name').fill('Overflow');await press('Enter');
  assert.match(await status(),/E7 contains data/);assert.deepEqual(await snapshot(),added);
  await click('Restore');await click('Back');
  await criteria('Date','=');assert.equal(await size(),'1');assert.equal(await field('Name').inputValue(),'=RAND()');
  await click('Clear criteria');
  await field('Record number').fill('1');await press('Enter');
  await run(()=>put(current(),6,3,'Beside Jo'));
  await drop();assert.equal(await field('Name').inputValue(),'Jo');
  const after=await source();
  assert.deepEqual(after.slice(0,7),['Jo','=C3*D3','=C4*D4','=C5*D5','','Reserved','Beside Jo']);
  assert.match(after[7][0],/#REF!/);
  assert.deepEqual(after[7].slice(1),['=Ledger!C3','=SUM(Ledger!E3:E4)','=Ledger!E7']);
  assert.deepEqual(after[8],{C3:'Check the quantity.'});assert.deepEqual(after[9],[2,2,2,4]);
  await click('Close');
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/FormLists.xlsx',bytes);
  await openFile('Entries.xlsx',bytes);await p.waitForFunction(()=>book.name==='Entries');
  assert.deepEqual(await run(()=>[valueAt(1,4),valueAt(4,4),model.getCell(1,1,3).text]),['=RAND()','9','53']);

  // The last body row can be removed and re-created without shifting the template twice.
  await run(()=>{
    const s=sheet('Stock',[['Item','Qty','Double'],['Sugar','5','=B2*2'],['Syrup','4','=B3*2']]);
    loadBook({name:'Stock',index:0,sheets:[s]});createTable([0,0,2,2],'Inputs');
  });
  await open('A2');await drop();
  assert.deepEqual(await run(()=>[raw(2,1),valueAt(2,1),current().tables[0].columns[2].formula]),['=B2*2','8','=B2*2']);
  await drop();await dialog.getByText('This list has no records.').waitFor();
  await click('New');await field('Item').fill('Saddle');await field('Qty').fill('7');await press('Enter');
  await click('Back');assert.equal(await field('Double').inputValue(),'14');
  assert.deepEqual(await run(()=>[raw(2,1),current().tables[0].range]),['=B2*2',[0,0,2,1]]);
  await click('Close');

  await run(()=>{
    const s=sheet('Private',[['Name','Rate','Total'],['Ana','2','=B2*457'],['Kim','5','=B3*457'],['Jon','1','=B4*457']]);
    s.protection={sheet:true};s.hiddenRows=[2];
    for(let i=2;i<=4;i++){
      s.styles['B'+i]={locked:false};s.styles['C'+i]={hideFormula:true};
    }
    loadBook({name:'Private',index:0,sheets:[s]});
  });
  await open('B2');assert.equal(await size(),'2');
  assert.equal(await button('New').count(),0);assert.equal(await button('Delete').count(),0);
  assert.equal(await field('Name').isEditable(),false);assert.equal(await field('Total').isEditable(),false);
  await click('Find Next');assert.equal(await field('Name').inputValue(),'Jon');
  await field('Rate').fill('3');await preview();assert.equal(await field('Total').inputValue(),'1371');
  assert.doesNotMatch(await dialog.evaluate(d=>d.outerHTML),/B4\*457/);
  await press('Enter');await click('Close');assert.equal(await run(()=>valueAt(2,3)),'1371');
  await run(()=>{
    const s=sheet('List',[seq(33).map(i=>'Field '+(i+1)),seq(33).map(i=>''+i)]);
    loadBook({name:'Fields',index:0,sheets:[s,sheet('Other',[])]});
    selectRect([0,0,32,1]);
  });
  await assert.rejects(run(()=>dataFormSource()),/32 fields/);
  await run(()=>{selectRect([0,0,31,1]);dataForm()});
  await p.setViewportSize({width:390,height:790});
  await dialog.waitFor();assert.equal(await field('Field 32').inputValue(),'31');
  await shot('form73phone');
  const overflow=()=>dialog.evaluate(el=>[el,...el.querySelectorAll('form,section,.df-navigation,.df-top,.df-list,.row')].filter(n=>n.scrollWidth>n.clientWidth+2).map(n=>n.className));
  assert.deepEqual(await overflow(),[]);
  await field('Field 32').focus();await press('PageDown');await click('Criteria');
  await shot('form73phoneCriteria');assert.deepEqual(await overflow(),[]);
  await press('Escape');await press('Escape');await dialog.waitFor({state:'hidden'});
  await run(()=>{book.selectedSheets=['List','Other']});
  await assert.rejects(run(()=>dataFormSource()),/Ungroup/);
});
