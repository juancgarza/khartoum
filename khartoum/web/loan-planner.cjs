'use strict';
const fs=require('node:fs'),path=require('node:path');
require('./harness.cjs')('Loan planner previews, validation, worksheet grouping, 1904 dates and protection',
async({p,run,press,menu,assert,exportFile,openFile})=>{
  const ui=p.getByRole('dialog',{name:'Loan planner'});
  const set=(key,v)=>ui.locator('#loan-'+key).fill(String(v));
  const button=ui.locator('button.primary');
  const command=async()=>{
    await press('F1');await p.getByRole('combobox',{name:'Find command'}).fill('loan planner');
    await press('Enter');await ui.waitFor();
  };
  const accept=async()=>{await button.click();await ui.waitFor({state:'detached'})};
  const shot=async name=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-loan-'+name+'.png'})};
  const err=()=>run(()=>model.results.map(t=>[...t.cells.values()].filter(c=>c.type===16).length).reduce((a,b)=>a+b,0));
  await run(()=>{
    const s=sheet('Plan',[['819']]),pay=sheet('payments',[['=Loan_APR+1']]);
    loadBook({name:'Pricing',index:0,sheets:[s,pay],date1904:true,dateOrder:'DMY',region:'fr-FR',
      selectedSheets:['Plan','payments'],names:[{name:'Loan_APR',formula:'Plan!$A$1',scope:null}]});
  });
  const before=await run(()=>serializeBook());
  await command();
  for(const [key,bad,good] of [['deposit',32000,5000],['price',0,32000],['extra','2.574',100],['rate',101,7.5],
    ['months',361,60],['months',2.5,60],['life',0,5],['salvage',-1,20],['start','1903-12-31','2027-01-31']]){
    await set(key,bad);assert(await button.isDisabled(),key);
    assert.equal(await ui.locator('#loan-'+key).getAttribute('aria-invalid'),'true',key);
    await set(key,good);assert(await button.isEnabled(),key);
  }
  assert.equal(await ui.locator('.loan-payment').textContent(),'$541.02');
  assert.deepEqual(await ui.locator('dd').allTextContents(),['$27,000.00','$641.02','50 of 60','Mar 31, 2031']);
  assert.equal(await ui.locator('svg .loan-extra').count(),1);await shot('preview');
  await set('extra',250);
  assert.deepEqual(await ui.locator('dd').allTextContents(),['$27,000.00','$791.02','39 of 60','Apr 30, 2030']);
  await p.setViewportSize({width:390,height:828});await shot('phone');
  assert(await ui.evaluate(el=>el.scrollWidth<=el.clientWidth+1&&el.scrollHeight<=el.clientHeight+1));
  assert.equal(await run(()=>serializeBook()),before);
  await p.setViewportSize({width:1320,height:884});await accept();
  const currentPlan=()=>run(()=>[book.index,book.names.length,groupedSheets(),book.sheets.map(s=>s.name),
    current().plots[0].sheet,numberAt(5,4),numberAt(3,7),numberAt(8,12),valueAt(7,18),model.getCell(1,1,1).text]);
  const expected=[2,11,[],['Plan','payments','Plan 2','Payments 2','Baseline','Equipment'],'Baseline',46418-1462,47603-1462,39,'TOTALS MATCH','820'];
  assert.deepEqual(await currentPlan(),expected);
  assert.equal(await err(),0);
  await press('Control+z');
  assert.equal(await run(()=>serializeBook()),before);
  await press('Control+y');assert.deepEqual(await currentPlan(),expected);
  const data=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(path.join(process.env.AUDIT_OUT,'Loan1904.xlsx'),data);
  await openFile('Loan1904.xlsx',data);await p.waitForFunction(()=>book.name==='Loan1904');
  assert.deepEqual(await currentPlan(),expected);assert.equal(await err(),0);
  assert.equal(await run(()=>importChecks.get(book)?.changes||0),0);
  await command();await set('rate',0);await set('months',360);await set('extra',37.5);
  await set('start','1904-01-31');
  assert.deepEqual(await ui.locator('dd').allTextContents(),['$27,000.00','$112.50','240 of 360','Jan 31, 1924']);
  await accept();
  assert.deepEqual(await run(()=>[book.sheets.length,current().name,book.names.length,current().plots[0].sheet,
    numberAt(5,4),numberAt(8,12),numberAt(5,7),model.getCell(book.index+1,3,2).text,model.getCell(book.index-4,13,9).text]),
    [10,'Plan 3',21,'Baseline 2',30,240,0,'59','39']);
  assert.equal(await err(),0);
  await press('Control+z');assert.deepEqual(await currentPlan(),expected);
  await run(()=>change(()=>{book.structure={lockStructure:true}},true));
  const protectedBook=await run(()=>serializeBook());
  assert.equal(await run(()=>{try{createLoan(projectorTerms,true)}catch(e){return /Unprotect/.test(e.message)}return false}),true);
  await menu('Data','What-if analysis…');
  await p.locator('.trial-choice').filter({hasText:'Loan planner'}).click();
  const destination=ui.getByLabel('Destination');
  assert.equal(await destination.inputValue(),'new');
  assert(await destination.locator('option[value="add"]').isDisabled());
  await set('months',1);await set('extra',50000);await set('start','2028-01-31');
  assert.deepEqual(await ui.locator('dd').allTextContents(),['$27,000.00','$27,168.75','1 of 1','Feb 29, 2028']);
  await accept();
  assert.deepEqual(await run(()=>[book.name,book.sheets.length,valueAt(3,7),valueAt(7,18)]),['Equipment loan',4,'2/29/2028','TOTALS MATCH']);
  assert.equal(await err(),0);
  await press('Control+z');assert.equal(await run(()=>serializeBook()),protectedBook);
},{offline:true});
