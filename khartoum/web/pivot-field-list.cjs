'use strict';
const fs=require('node:fs'),{execFileSync}=require('node:child_process');
require('./harness.cjs')('PivotTable Fields, live changes, keyboard moves, filters and deferred updates',
async({p,run,menu,assert,go,press,exportFile,openFile})=>{
  const ui=p.locator('#pivotFieldList');
  const area=name=>ui.getByRole('group',{name,exact:true});
  const box=name=>ui.getByRole('checkbox',{name,exact:true});
  const chip=(zone,name)=>area(zone).getByRole('button',{name,exact:true});
  const b=(ctx,name)=>ctx.getByRole('button',{name,exact:true});
  const choose=name=>b(p.locator('#menu'),name).click();
  const drag=async(name,zone)=>ui.locator('.pfl-entry').filter({has:p.getByRole('checkbox',{name,exact:true})}).dragTo(area(zone));
  const report=()=>run(()=>pivotOptions(current().pivotViews[0]));
  const data=()=>run(()=>{
    const v=current().pivotViews[0],[x,y]=v.first,[,,r,d]=v.range;
    return seq(d-y+1).map(j=>seq(r-x+1).map(i=>valueAt(x+i,y+j)));
  });
  const shot=name=>process.env.AUDIT_OUT&&process.env.SHOTS?p.screenshot({path:process.env.AUDIT_OUT+'/fields-'+name+'.png'}):null;
  const checkSize=async()=>{
    assert.equal(await ui.evaluate(el=>el.scrollWidth<=el.clientWidth+1&&el.getBoundingClientRect().bottom<=window.innerHeight),true);
    assert.equal(await run(()=>$('viewport').clientHeight>55&&$('viewport').clientWidth>180),true);
  };
  await run(()=>{
    const sales=sheet('Sales',[
      ['Region','Venue','Level','Tickets','Amount','Date'],
      ['East','Opera','Floor','10','100','45305'],['East','Opera','Box','4','80','45305'],['East','Loft','Box','3','45','45306'],
      ['West','Apollo','Floor','7','70','45305'],['West','Apollo','Box','5','100','45306'],['West','Regal','Balcony','4','56','45306']
    ]);
    for(let i=2;i<=7;i++)sales.styles['F'+i]={numFmt:'mmm d'};
    loadBook({name:'Box office',index:0,sheets:[sales]});createTable([0,0,5,6],'Orders');
  });
  await go('B3');await menu('Data','PivotTable Fields…');
  await ui.waitFor();await shot('start');
  assert.equal(await b(ui,'Create PivotTable').isDisabled(),true);
  await box('Region').check();await box('Date').check();await chip('Columns','Date').waitFor();
  await box('Date').uncheck();
  await ui.getByLabel('Search fields').fill('moun');
  assert.equal(await ui.locator('.pfl-entry').count(),1);
  await press('Enter');await press('Space');await chip('Values','Sum of Amount').waitFor();
  await ui.getByLabel('Search fields').focus();await press('Escape');
  await b(ui,'Sort fields alphabetically').click();
  assert.deepEqual(await ui.locator('.pfl-entry label').allTextContents(),['Amount','Date','Level','Region','Tickets','Venue']);
  await b(ui,'Sort fields alphabetically').click();
  await drag('Level','Filters');await chip('Filters','Level · (All)').waitFor();
  await checkSize();await shot('new');await b(ui,'Create PivotTable').click();
  assert.deepEqual(await data(),[['225'],['226'],['451']]);
  assert.deepEqual((await report()).pageFields,['Level']);
  assert.equal(await box('Defer layout update').isChecked(),false);
  await chip('Filters','Level · (All)').click();await choose('Report filter…');
  const filter=p.getByRole('dialog',{name:'Report filter'});
  await filter.getByLabel('Report filter Level').selectOption({label:'Box'});
  await b(filter,'Apply').click();assert.deepEqual(await data(),[['125'],['100'],['225']]);
  await go('A1');await press('Control+z');await chip('Filters','Level · (All)').waitFor();
  assert.deepEqual(await data(),[['225'],['226'],['451']]);
  await press('F6');assert.equal(await run(()=>$('pivotFieldList').contains(document.activeElement)),true);
  await press('Shift+F6');assert.equal(await run(()=>document.activeElement===grid),true);
  await box('Defer layout update').check();
  await drag('Venue','Rows');await box('Tickets').check();
  await chip('Rows','Venue').focus();await press('Alt+ArrowUp');
  assert.deepEqual(await area('Rows').locator('button').allTextContents(),['Venue','Region']);
  await press('Enter');await press('Enter');
  assert.deepEqual(await area('Rows').locator('button').allTextContents(),['Region','Venue']);
  await chip('Columns','∑ Values').dragTo(area('Rows'),{targetPosition:{x:70,y:72}});
  await chip('Rows','∑ Values').waitFor();
  await ui.getByLabel('Report layout').selectOption('outline');
  assert.deepEqual((await report()).rowFields,['Region']);
  assert.deepEqual(await data(),[['225'],['226'],['451']]);
  await shot('defer');await b(ui,'Update').click();
  const changed=await report();
  assert.equal(changed.byRow,true);assert.equal(changed.measurePosition,2);
  assert.deepEqual(changed.rowFields,['Region','Venue']);
  assert.deepEqual((await data()).slice(-2),[['451'],['33']]);
  await go('A1');await press('Control+z');assert.deepEqual(await data(),[['225'],['226'],['451']]);
  await press('Control+y');await chip('Rows','∑ Values').waitFor();
  await box('Defer layout update').uncheck();
  await chip('Rows','∑ Values').click();await choose('Move to Columns');
  assert.deepEqual((await data()).at(-1),['451','33']);
  await shot('desktop');
  await p.setViewportSize({width:390,height:844});await checkSize();await shot('phone');
  await p.setViewportSize({width:1320,height:884});
  await chip('Values','Sum of Amount').click();await choose('Add to Values again');
  await chip('Values','Sum of Amount 2').click();await choose('Value Field Settings…');
  const settings=p.getByRole('dialog',{name:'Value Field Settings'});
  await settings.getByLabel('Value caption').fill('Share');
  await settings.getByLabel('Show values as').selectOption('percentOfTotal');
  await settings.getByLabel('Value number format').selectOption('0.00%');
  await shot('settings');await b(settings,'Apply').click();await chip('Values','Share').waitFor();
  assert.deepEqual((await data()).at(-1),['451','33','1']);
  assert.equal((await report()).values[2].format,'0.00%');
  await chip('Values','Share').click();await choose('Move to beginning');
  assert.deepEqual((await data()).at(-1),['1','451','33']);
  await chip('Values','Sum of Amount').click();await choose('Value Field Settings…');
  await settings.getByLabel('Value number format').selectOption('"$"#,##0.00');
  await b(settings,'Apply').click();
  await chip('Values','Sum of Tickets').dragTo(area('Source fields'));
  assert.deepEqual((await data()).at(-1),['1','451']);
  assert.equal(await box('Tickets').isChecked(),false);
  await shot('share');
  await b(ui,'Close PivotTable Fields').click();await go('A1');
  await p.click('#pivotFields');await ui.waitFor();
  assert.equal(await run(()=>current().pivotViews[0].pageFields[0]),'Level');
  await press('Escape');await ui.waitFor({state:'detached'});
  const file=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/FieldList.xlsx',file);
  if(process.env.OPENPYXL)execFileSync('python3',['-c',`
from openpyxl import load_workbook
import io,sys
p=load_workbook(io.BytesIO(sys.stdin.buffer.read()))['Pivot']._pivots[0]
assert len(p.rowFields)==2 and len(p.pageFields)==1 and p.pageFields[0].item is None
assert [d.name for d in p.dataFields]==['Share','Sum of Amount']
assert p.dataFields[0].showDataAs=='percentOfTotal' and p.dataFields[0].numFmtId!=p.dataFields[1].numFmtId
`],{input:file});
  await openFile('FieldList.xlsx',file);await p.waitForFunction(()=>book.name==='FieldList');
  await go('Pivot!A1');await menu('Data','Refresh pivot table');
  assert.deepEqual((await data()).at(-1),['1','451']);
  assert.deepEqual((await report()).values.map(v=>v.format),['0.00%','"$"#,##0.00']);
  assert.deepEqual((await report()).pageFields,['Level']);
  await run(()=>change(()=>set(4,1,'Stay')));
  await p.click('#pivotFields');await box('Tickets').check();
  assert.match(await ui.locator('.pfl-status').textContent(),/existing data at E2/);
  assert.deepEqual((await data()).at(-1),['1','451']);
  assert.equal(await run(()=>raw(4,1)),'Stay');
  await b(ui,'Discard field changes').click();await box('Venue').uncheck();
  assert.deepEqual((await report()).rowFields,['Region']);
  await go('Sales!E3');await ui.waitFor({state:'detached'});await p.keyboard.type('90');await press('Enter');
  await go('Pivot!A1');await press('Alt+F5');
  assert.deepEqual((await data()).at(-1),['1','461']);
});
