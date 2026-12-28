'use strict';
const fs=require('node:fs'),{execFileSync}=require('node:child_process');
require('./harness.cjs')('Values on rows, group order, expand and collapse, and report totals',
async({p,assert,run,go,menu,press,exportFile,openFile})=>{
  await run(()=>{
    loadBook({name:'Channels',index:0,sheets:[sheet('Source',[
      ['Region','Store','Channel','Sales','Units'],
      ['East','Alpha','A','10','1'],['East','Alpha','B','20','2'],
      ['East','Beta','A','40','4'],['West','Gamma','B','50','5'],['West','Delta','A','30','3']
    ])]});
    createTable([0,0,4,5],'Ledger');
  });
  await go('B3');await menu('Data','Pivot table…');
  const ui=p.locator('.pivot-editor');
  const input=name=>ui.getByLabel(name,{exact:true});
  const pick=(name,value)=>input(name).selectOption(value);
  const button=name=>ui.getByRole('button',{name,exact:true});
  await pick('Column field','2');await button('Add row field').click();
  await pick('Row field 2','1');await pick('Value field','3');
  await button('Add value').click();await pick('Value field 2','4');
  await pick('Summarize by 2','SUM');
  await ui.locator('.pivot-layout summary').click();
  await pick('Show values in','rows');await pick('Total position','columns');await pick('Row subtotals','top');
  await pick('Order of Region','descending');await pick('Sort Region by','0');
  await pick('Order of Store','ascending');
  await button('Preview').click();assert.equal(await ui.locator('.problem').textContent(),'');
  await p.waitForFunction(()=>document.querySelector('.pivot-preview .summary-sample')?.textContent.includes('West'));
  if(process.env.SHOTS){
    await p.screenshot({path:'/tmp/kh-pivot-order.png'});
    await p.setViewportSize({width:390,height:844});
    await input('Order of Region').scrollIntoViewIfNeeded();
    assert.ok(await ui.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
    await p.screenshot({path:'/tmp/kh-pivot-order-mobile.png'});
    await p.setViewportSize({width:1320,height:884});
  }
  await button('Create').click();
  const state=()=>run(()=>values.map((_,y)=>seq(5).map(x=>valueAt(x,y))));
  const check=async(collapsed=false)=>{
    const rows=await state();
    assert.deepEqual(rows[0],['Region','Store','Values','A','B']);
    assert.deepEqual(rows[1],['West','Total','Sum of Sales','30','50']);
    assert.deepEqual(rows[2],['West','Total','Sum of Units','3','5']);
    if(!collapsed){
      assert.deepEqual(rows[3].slice(0,4),['West','Delta','Sum of Sales','30']);
      assert.deepEqual(rows[6],['West','Gamma','Sum of Units','','5']);
    }
    assert.deepEqual(rows[collapsed?3:7],['East','Total','Sum of Sales','50','20']);
    assert.deepEqual(rows.at(-1),['Grand total','','Sum of Units','8','7']);
    assert.equal(rows.length,collapsed?11:15);
  };
  await check();
  await go('A2');await p.locator('#cell-A2').dblclick();await check(true);
  await press('Control+z');await check();
  await go('A2');await menu('Data','Collapse item');await check(true);
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Stacked.xlsx',bytes);
  if(process.env.OPENPYXL)execFileSync('python3',['-c',String.raw`
from io import BytesIO
import sys,openpyxl
s=openpyxl.load_workbook(BytesIO(sys.stdin.buffer.read()),data_only=True)['Pivot']
p=s._pivots[0]
assert p.dataOnRows and [f.x for f in p.rowFields]==[0,1,-2]
region=p.pivotFields[0]
assert region.sortType=='descending' and region.subtotalTop
assert not region.items[0].sd and region.items[1].sd
assert region.autoSortScope.pivotArea.references[0].field==4294967294
assert not p.rowGrandTotals and p.colGrandTotals
assert s['D2'].value==30 and s['E11'].value==7
`],{input:bytes});
  await openFile('Stacked.xlsx',bytes);await p.waitForFunction(()=>book.name==='Stacked');await go('Pivot!A2');await check(true);
  await menu('Data','Refresh pivot table');await check(true);
  await menu('Data','Expand item');await check();
  await menu('Data','Collapse entire field');assert.equal((await state()).length,7);
  await menu('Data','Expand entire field');await check();
  await menu('Data','Edit pivot table…');
  await ui.locator('.pivot-layout summary').click();
  assert.equal(await input('Sort Region by').inputValue(),'0');
  await pick('Place values','1');await button('Refresh').click();
  const ordered=await state();
  assert.deepEqual(ordered[0],['Region','Values','Store','A','B']);
  assert.deepEqual(ordered[1],['West','Sum of Sales','Total','30','50']);
  assert.deepEqual(ordered[2].slice(0,4),['West','Sum of Sales','Delta','30']);
  assert.deepEqual(ordered[4],['West','Sum of Units','Total','3','5']);
  await run(()=>loadBook(fromExcel(excelBytes(),'Positions')));
  await go('Pivot!A2');await menu('Data','Edit pivot table…');
  await ui.locator('.pivot-layout summary').click();
  assert.equal(await input('Place values').inputValue(),'1');
  await button('Refresh').click();assert.deepEqual(await state(),ordered);
  await run(()=>writeCells(()=>set(7,0,'=GETPIVOTDATA("Units",A1,"Region","West","Store","Gamma","Channel","B")')));
  assert.equal(await run(()=>valueAt(7,0)),'5');
  await go('Source!D2');await run(()=>writeCells(()=>set(3,1,'90')));
  await go('Pivot!D2');await menu('Data','Refresh pivot table');
  assert.deepEqual((await state())[1],['East','Sum of Sales','Total','130','20']);
});
