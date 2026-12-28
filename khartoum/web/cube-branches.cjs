'use strict';
const fs=require('node:fs'),{zipSync,unzipSync}=require('fflate');
require('./harness.cjs')('Chained lookup tables, propagated filters, edits, Excel export and fallback',
async({p,run,click,menu,press,assert,exportFile,openFile})=>{
  await run(()=>{
    const orders=[['Product','Revenue'],['A','30'],['B','65'],['C','40'],['A','90']];
    const products=[['Product','Line','Cost'],['A','1','4'],['B','1','18'],['C','2','23'],['D','2','20']];
    const lines=[['Line','Group','Rate'],['1','First','0.5'],['2','Second','0.25']];
    loadBook({name:'Source',index:0,sheets:[sheet('Transactions',orders),sheet('Catalog',products),sheet('Rates',lines)]});
    createTable([0,0,1,4],'Orders');
    switchTo(1);createTable([0,0,2,4],'Products');
    switchTo(2);createTable([0,0,2,2],'Lines');switchTo(0);
  });
  await menu('Data','Data model…');
  const dlg=p.locator('.model-panel');
  const field=name=>dlg.getByLabel(name,{exact:true});
  await click('Add relationship');await click('Add relationship');
  await field('Source table 2').selectOption('Products');
  await field('Transaction key 2').selectOption('Line');
  await field('Unique key 2').selectOption('Line');
  await field('Remove relationship 1').click();assert.match(await dlg.locator('.problem').textContent(),/relationships starting at Products/);
  await field('Rank members by field').selectOption('6');
  for(const [label,expr] of [
    ['Fees','SUMX(Orders, Orders[Revenue]*RELATED(Lines[Rate]))'],
    ['Cost','SUM(Products[Cost])'],
    ['Available','CALCULATE(CALCULATE(COUNTROWS(Lines), Products),Products[Cost] > 10)']
  ]){
    await click('Formula measure…');
    const e=p.locator('.model-expression');
    await e.getByLabel('Formula measure name').fill(label);
    await e.getByLabel('Measure formula').fill('='+expr);
    await e.getByRole('button',{name:'Add',exact:true}).click();
    assert.equal(await e.count(),0,await e.count()?await e.locator('.problem').textContent():'');
  }
  assert.equal(await dlg.locator('.problem').textContent(),'');
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-cube-branch.png'});
  await p.setViewportSize({width:390,height:844});
  await field('Source table 2').scrollIntoViewIfNeeded();
  assert.ok(await dlg.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-cube-branch-mobile.png'});
  await p.setViewportSize({width:1320,height:884});
  await click('Create report');
  const grid=()=>run(()=>[1,4,5].map(j=>seq(5).map(x=>valueAt(x,j))));
  const expected=[['Grand total','225','102.5','65','2'],['First','185','92.5','22','1'],['Second','40','10','43','1']];
  assert.deepEqual(await grid(),expected);
  const file=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Branches.xlsx',file);
  await openFile('Links.xlsx',file);await p.waitForFunction(()=>book.name==='Links');
  assert.deepEqual(await grid(),expected);
  assert.equal(await run(()=>book.dataModel.links[1].from),'Products');
  await run(()=>{
    switchTo(1);
    writeCells(()=>set(1,0,'Category'));
    change(()=>{const t=current().tables[0];rewriteTable(t,'rename','Parts');t.name='Parts'});
    switchTo(3);
  });
  assert.deepEqual(await run(()=>book.dataModel.links[1]),{from:'Parts',table:'Lines',key:'Line',field:'Category'});
  assert.deepEqual(await grid(),expected);
  const changeGroup=()=>run(()=>{switchTo(1);writeCells(()=>set(1,2,'2'));switchTo(3)});
  await changeGroup();
  const changed=[['Grand total','225','86.25','65','1'],['First','120','60','4',''],['Second','105','26.25','61','1']];
  assert.deepEqual(await grid(),changed);
  const zip=unzipSync(file);delete zip['customXml/item1.xml'];
  await openFile('Fallback.xlsx',Buffer.from(zipSync(zip)));await p.waitForFunction(()=>book.name==='Fallback');
  assert.equal(await run(()=>book.dataModel),undefined);
  assert.deepEqual(await grid(),expected);
  await changeGroup();assert.deepEqual(await grid(),changed);
  await press('Control+z');
  assert.equal(await run(()=>current().name),'Catalog');
  await run(()=>switchTo(3));assert.deepEqual(await grid(),expected);
});
