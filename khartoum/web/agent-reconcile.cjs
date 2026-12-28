'use strict';
const fs=require('node:fs'),Excel=require('exceljs');
require('./harness.cjs')('Reconcile tables in the worksheet, inspect split payments, save a recipe and undo the report',
async({run,p,assert,menu,press,go})=>{
  const work=p.locator('.agent-workbench[open]'),field=name=>work.getByLabel(name,{exact:true});
  const btn=name=>work.getByRole('button',{name,exact:true}),click=name=>btn(name).click();
  const shot=async name=>{if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:process.env.AUDIT_OUT+'/rc-'+name+'.png'})};
  const error=()=>work.locator('.problem').textContent();
  const ledger=work.getByRole('table',{name:'Reconciliation groups'});
  const cols=()=>work.locator('.rc-metrics b').allTextContents();
  const snapshot=()=>run(()=>[serializeBook(),undo.length,model.lastCalculation]);
  const download=async button=>{
    const pending=p.waitForEvent('download');await click(button);
    return fs.readFileSync(await (await pending).path());
  };
  await run(()=>{loadBook(continuityWorkbook());selectRect([1,7,7,19])});
  const before=await snapshot();
  const open=async()=>{
    await menu('Review','Reconcile tables…');
    assert.equal(await field('Left range').inputValue(),'Shows!B8:H20');
    await field('Right range').fill('Shows!B8:H20');
    await click('Match columns');assert.equal(await error(),'');
    await click('Add key');
    assert.equal(await field('Right key 2').inputValue(),'Screening');
    await field('Compare amounts').check();
    await field('Left amount').selectOption('Gross');await field('Right amount').selectOption('Register');
    await field('Round each amount').selectOption('2');
    await shot('options');
  };
  await open();
  await field('Absolute tolerance').fill('-1');await click('Reconcile');
  assert.match(await error(),/nonnegative/);await field('Absolute tolerance').fill('0');
  await click('Reconcile');assert.equal(await error(),'');
  assert.deepEqual(await cols(),['11','1','0','24']);
  assert.match(await ledger.innerText(),/Invalid amount/);await shot('results');
  await field('Filter groups').selectOption('all');
  assert.equal(await ledger.locator('tbody tr').count(),10);
  await click('Next');assert.equal(await ledger.locator('tbody tr').count(),2);
  await click('Previous');await field('Search key values').fill('evening');
  assert.equal(await ledger.locator('tbody tr').count(),3);
  await click('Group 3');assert.match(await work.innerText(),/missing, nonnumeric/);await shot('drill');
  await click('Back to groups');assert.equal(await field('Search key values').inputValue(),'evening');
  const bytes=await download('Excel report'),copy=new Excel.Workbook();await copy.xlsx.load(bytes);
  assert.equal(copy.getWorksheet('Groups').rowCount,17);
  assert.equal(copy.getWorksheet('Sources').rowCount,29);
  assert(!JSON.stringify(copy.model).includes('Evening'));
  assert.deepEqual(await snapshot(),before);
  await click('Add to recipe');const recipe=JSON.parse(await download('Save recipe'));
  assert.deepEqual(recipe.steps,[{tool:'reconcile_tables',args:{
    left:{range:'Shows!B8:H20',keys:['Date','Screening'],amount:'Gross'},
    right:{range:'Shows!B8:H20',keys:['Date','Screening'],amount:'Register'},
    text:'exact',duplicates:'review',tolerance:0,decimals:2
  }}]);
  await click('Run recipe');await btn('Save results').waitFor();
  assert.match(await work.innerText(),/11 of 12 checks passed/);
  await click('Shows!F11');assert.equal(await p.inputValue('#address'),'F11');
  await run(()=>selectRect([1,7,7,19]));await open();
  await click('Reconcile');await field('Include key values and amounts in exports').check();
  await click('Add report sheet');
  assert.deepEqual(await run(()=>[current().name,undo.length,valueAt(1,7),valueAt(7,7),valueAt(6,7)]),
    ['Reconciliation',before[1]+1,'Invalid amount','360','']);
  await press('Control+z');assert.equal((await snapshot())[0],before[0]);
  await run(()=>{
    const ledger=(name,rows)=>{
      const s=sheet(name,rows);
      s.tables=[{name:name+'List',range:[0,0,1,rows.length-1],header:true,style:'TableStyleMedium2',stripes:true,totals:false,
        columns:rows[0].map(name=>({name}))}];
      return s;
    };
    loadBook({name:'Split sale',index:0,sheets:[
      ledger('Orders',[['Receipt','Total'],['R1','20'],['R2','10']]),
      ledger('Bank',[['Receipt','Paid'],['R1','6'],['R2','10'],['R1','14']])
    ]});
  });
  await go('B2');await p.setViewportSize({width:358,height:701});
  await menu('Review','Agent workbench…');await click('Reconcile tables');
  assert.equal(await field('Left source').inputValue(),'OrdersList');
  assert.equal(await field('Right source').inputValue(),'BankList');
  await shot('phone-sources');await click('Match columns');
  await field('Compare amounts').check();await shot('phone-columns');
  await click('Reconcile');assert.deepEqual(await cols(),['1','1','1','5']);
  assert.match(await ledger.innerText(),/Duplicate key/);
  await click('Edit comparison');await field('Repeated keys').selectOption('group');await click('Reconcile');
  assert.deepEqual(await cols(),['2','0','1','5']);
  assert(await work.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  assert(await work.locator('.aw-view').evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  await shot('phone-results');await click('Group 1');
  await shot('phone-entries');
  await click('Bank!B4');assert.equal(await p.inputValue('#address'),'B4');
  assert.equal(await run(()=>current().name),'Bank');
},{offline:true});
