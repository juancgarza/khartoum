'use strict';
const fs=require('node:fs');
const {unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Calendar and numeric PivotTable groups and a measures-only report',async({run,p,menu,go,click,press,assert,exportFile,openFile})=>{
  await run(()=>{
    const s=sheet('Receipts',[['Trading day','Amount','Pieces'],
      ['2025-04-01','74','25'],['2024-01-01','19','7'],['2025-01-04','13','3'],
      ['2025-01-05','14','11'],['2024-10-28','36','12']]);
    for(let i=2;i<=6;i++)s.styles['A'+i]={format:'date'};
    loadBook({name:'Grouped',index:0,sheets:[s]});
    createTable([0,0,2,5],'Receipts');
  });
  await go('A1');await menu('Data','Pivot table…');
  const dialog=p.locator('.pivot-editor');
  const pick=(title,value)=>dialog.getByLabel(title,{exact:true}).selectOption(value);
  await pick('Group row field','years');
  await click('Add row field');
  await pick('Row field 2','0');await pick('Group row field 2','months');
  await pick('Value field','1');
  await dialog.getByText('Preview',{exact:true}).click();
  assert.equal(await dialog.locator('.problem').textContent(),'');
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-grouping.png'});
  await dialog.locator('.primary').click();
  const expected=[
    ['Years (Trading day)','Months (Trading day)','Sum of Amount'],
    ['2024','Jan','19'],['2024','Oct','36'],['2024','Total','55'],
    ['2025','Jan','27'],['2025','Apr','74'],['2025','Total','101'],['Grand total','','156']
  ];
  const check=async()=>assert.deepEqual(await run(()=>seq(8).map(y=>seq(3).map(x=>valueAt(x,y)))),expected);
  await check();
  await go('C5');
  await run(()=>showPivotDetails());
  assert.deepEqual(await run(()=>values.slice(1).map(row=>row[1])),['13','14']);
  await press('Control+z');
  const install=({name,fields,groups})=>run(({name,fields,groups})=>{
    const source=book.sheets[1].pivotViews[0].source;
    const spec={name,source,rowFields:fields,colFields:[],pages:[],values:[pivotValue('Amount','SUM')],totals:true,subtotals:true,groups};
    putPivot(buildPivotLayout(spec));
  },{name,fields,groups});
  await install({name:'Units',fields:['By tens'],groups:[{name:'By tens',field:'Pieces',unit:'range',step:10}]});
  const groups=[['By tens','Sum of Amount'],['0-9','32'],['10-19','50'],['20-29','74'],['Grand total','156']];
  assert.deepEqual(await run(()=>values),groups);
  await install({name:'AllSales',fields:[]});
  assert.deepEqual(await run(()=>values),[['Sum of Amount'],['156']]);
  const file=await exportFile('Excel workbook (.xlsx)');
  if(process.env.GROUP_XLSX)fs.writeFileSync(process.env.GROUP_XLSX,file);
  const parts=unzipSync(file);
  const cache=strFromU8(parts['xl/pivotCache/pivotCacheDefinition1.xml']);
  for(const unit of ['months','range','years'])assert(cache.includes('groupBy="'+unit+'"'));
  assert.equal(Object.keys(parts).filter(k=>/^xl\/pivotTables\/pivotTable\d+\.xml$/.test(k)).length,3);
  await openFile('Grouping.xlsx',file);
  assert.deepEqual(await run(()=>book.sheets.map(s=>s.pivotViews?.[0].groups?.map(g=>g.unit)||[])),[[],['years','months'],['range'],[]]);
  await run(()=>{switchTo(1);refreshPivot(current().pivotViews[0])});await check();
  await run(()=>{switchTo(2);refreshPivot(current().pivotViews[0])});
  assert.deepEqual(await run(()=>values),groups);
  await run(()=>{switchTo(3);refreshPivot(current().pivotViews[0])});
  assert.deepEqual(await run(()=>values),[['Sum of Amount'],['156']]);
  await run(()=>{switchTo(0);writeCells(()=>set(1,3,'20'));switchTo(1)});
  assert.equal(await run(()=>valueAt(2,4)),'34');
  await go('C5');await menu('Data','Edit pivot table…');
  assert.equal(await dialog.getByLabel('Group row field 2',{exact:true}).inputValue(),'months');
  await pick('Group row field 2','quarters');
  await dialog.locator('.primary').click();
  assert.deepEqual(await run(()=>values[4]),['2025','Qtr1','34']);
});
