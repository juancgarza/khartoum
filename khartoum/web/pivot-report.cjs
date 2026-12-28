'use strict';
const fs=require('node:fs'),{execFileSync}=require('node:child_process');
require('./harness.cjs')('Compact, outline and tabular PivotTables, repeat labels and blank lines',
async({p,run,press,go,menu,assert,exportFile,openFile})=>{
  const ui=p.locator('.pivot-editor');
  const input=name=>ui.getByLabel(name,{exact:true});
  const pick=(name,value)=>input(name).selectOption(value);
  const button=name=>ui.getByRole('button',{name,exact:true});
  const shot=name=>process.env.SHOTS&&process.env.AUDIT_OUT?p.screenshot({path:process.env.AUDIT_OUT+'/pivot-'+name+'.png'}):null;
  const layout=async()=>{
    await go('A1');await menu('Data','Edit pivot table…');
    await ui.locator('.pivot-layout summary').click();
  };
  const apply=async()=>{
    await button('Refresh').click();await ui.waitFor({state:'hidden'});
  };
  const get=addresses=>run(ids=>ids.split(' ').map(id=>valueAt(...position(id))),addresses);
  const matrix=()=>run(()=>{
    const [x,y,r,d]=current().pivotViews[0].range;
    return seq(d-y+1).map(j=>seq(r-x+1).map(i=>valueAt(i+x,j+y)));
  });
  async function roundTrip(name){
    const prev=await matrix(),record=await run(()=>{
      const v=current().pivotViews[0];return [v.first,v.range,pivotReportOptions(v),v.rows.map(r=>r.measure===-1)];
    });
    const file=await exportFile('Excel workbook (.xlsx)');
    if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/'+name+'.xlsx',file);
    if(process.env.OPENPYXL)execFileSync('python3',['-c',String.raw`
from io import BytesIO
from openpyxl import load_workbook
from zipfile import ZipFile
from xml.etree import ElementTree as ET
import sys
data=sys.stdin.buffer.read()
s=load_workbook(BytesIO(data),data_only=True)['Pivot']
p=s._pivots[0]
assert len(p.rowFields)>=3 and p.location.firstDataCol==int(sys.argv[1])
assert p.compact==(sys.argv[2]=='compact') and p.outline==(sys.argv[2]!='tabular')
assert bool(p.pivotFields[0].insertBlankRow)==(sys.argv[3]=='true')
root=ET.fromstring(ZipFile(BytesIO(data)).read('xl/pivotTables/pivotTable1.xml'))
extensions=root.findall('.//{http://schemas.microsoft.com/office/spreadsheetml/2009/9/main}pivotField')
assert len(extensions)==int(sys.argv[4]) and all(field.get('fillDownLabels') in ('1','true') for field in extensions)
`,String(record[0][0]),record[2].reportLayout,String(record[2].blankRows),String(record[2].repeatFields.length)],{input:file});
    await openFile(name+'.xlsx',file);await p.waitForFunction(n=>book.name===n,name);
    await go('Pivot!A1');
    assert.deepEqual(await matrix(),prev);
    assert.deepEqual(await run(()=>{
      const v=current().pivotViews[0];return [v.first,v.range,pivotReportOptions(v),v.rows.map(r=>r.measure===-1)];
    }),record);
    await menu('Data','Refresh pivot table');assert.deepEqual(await matrix(),prev);
  }
  await run(()=>{
    loadBook({name:'Theatre',index:0,sheets:[sheet('Sales',[
      ['Region','Venue','Level','Tickets','Amount'],
      ['East','Opera','Floor','10','100'],['East','Opera','Box','4','80'],['East','Loft','Box','3','45'],
      ['West','Apollo','Floor','7','70'],['West','Apollo','Box','5','100'],['West','Regal','A*','4','56']
    ])]});createTable([0,0,4,6],'Orders');
  });
  await go('A1');await menu('Data','Pivot table…');
  await button('Add row field').click();await pick('Row field 2','1');
  await button('Add row field').click();await pick('Row field 3','2');await pick('Value field','4');
  await ui.locator('.pivot-layout summary').click();
  await pick('Report layout','compact');await input('Compact indent').fill('2');
  await input('Compact header').fill('Ticket sales');await input('Grand total caption').fill('Box office');
  assert.equal(await input('Row subtotals').inputValue(),'top');
  assert.equal(await input('Repeat item labels').isVisible(),false);
  await input('Blank line after each outer item').check();await button('Preview').click();
  assert.equal(await ui.locator('.problem').textContent(),'');
  assert.match(await ui.locator('.summary-sample').textContent(),/Box office/);
  await input('Report layout').scrollIntoViewIfNeeded();await shot('layout');
  await p.setViewportSize({width:390,height:844});
  await input('Compact indent').scrollIntoViewIfNeeded();await shot('layout-phone');
  assert.ok(await ui.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  await p.setViewportSize({width:1320,height:884});
  await button('Create').click();await ui.waitFor({state:'hidden'});
  const compact=[['Ticket sales','Sum of Amount'],['East','225'],['Opera','180'],['Floor','100'],['Box','80'],['Loft','45'],
    ['Box','45'],['',''],['West','226'],['Apollo','170'],['Floor','70'],['Box','100'],['Regal','56'],['A*','56'],['',''],['Box office','451']];
  assert.deepEqual(await matrix(),compact);
  assert.deepEqual(await run(()=>[styleAt(0,2).indent,styleAt(0,3).indent,pivotIntersection(current().pivotViews[0],1,7)||null]),
    [2,4,null]);
  await run(()=>writeCells(()=>{
    set(8,1,'=GETPIVOTDATA("Amount",A1,"Region","East")');
    set(8,2,'=GETPIVOTDATA("Amount",A1,"Region","East","Venue","Opera","Level","Box")');
    set(8,3,'=GETPIVOTDATA("Amount",A1)');
  }));
  assert.deepEqual(await get('I2 I3 I4'),['225','80','451']);
  await go('A1');await shot('compact');
  await roundTrip('Compact');
  await go('A3');await p.locator('#cell-A3').dblclick();
  assert.deepEqual(await get('A3 B3 A4 I2 I3 I4'),['Opera','180','Loft','225','#REF!','451']);
  assert.deepEqual(await run(()=>current().pivotViews[0].collapsed),[{field:'Venue',value:'Opera'}]);
  await press('Control+z');assert.deepEqual(await matrix(),compact);
  await go('B3');await p.locator('#cell-B3').dblclick();
  assert.deepEqual(await run(()=>[current().tables[0].range,raw(4,1),raw(4,2)]),[[0,0,4,2],'100','80']);
  await press('Control+z');await layout();
  await pick('Report layout','outline');await pick('Row subtotals','bottom');
  await input('Blank line after each outer item').uncheck();await apply();
  assert.deepEqual((await matrix()).slice(0,6),[
    ['Region','Venue','Level','Sum of Amount'],['East','','',''],['','Opera','',''],
    ['','','Floor','100'],['','','Box','80'],['','Opera Total','','180']]);
  assert.deepEqual(await get('I2 I3 I4'),['225','80','451']);
  assert.deepEqual(await run(()=>[raw(3,1),pivotIntersection(pivotAt(3,1),3,1)||null]),['',null]);
  await shot('outline');await roundTrip('Outline');
  await layout();await input('Subtotals').uncheck();await apply();
  assert.deepEqual((await matrix()).at(-1),['Box office','','','451']);
  assert.deepEqual(await get('I2 I3 I4'),['#REF!','80','451']);
  await roundTrip('Without-subtotals');
  await layout();await pick('Report layout','tabular');await input('Repeat item labels').uncheck();await apply();
  assert.deepEqual((await matrix()).slice(0,4),[
    ['Region','Venue','Level','Sum of Amount'],['East','Opera','Floor','100'],['','','Box','80'],['','Loft','Box','45']]);
  assert.equal(await run(()=>!!pivotLabelHit(pivotAt(0,2),0,2)),false);
  await roundTrip('Suppressed');
  await layout();await input('Repeat item labels').check();await apply();
  assert.deepEqual(await get('A3 B3 C3 D3 I3 I4'),['East','Opera','Box','80','80','451']);
  await roundTrip('Tabular');
  await go('Sales!E3');await p.keyboard.type('90');await press('Enter');await go('Pivot!A1');
  assert.deepEqual(await get('D3 I3 I4'),['90','90','461']);
  await layout();await pick('Report layout','compact');await input('Subtotals').check();
  await button('Add value').click();await pick('Value field 2','3');await pick('Summarize by 2','SUM');
  await pick('Show values in','rows');await apply();
  assert.deepEqual((await matrix()).slice(0,8),[
    ['Ticket sales',''],['East',''],['Sum of Amount','235'],['Sum of Tickets','17'],['Opera',''],
    ['Sum of Amount','190'],['Sum of Tickets','14'],['Floor','']]);
  await roundTrip('Compact-measures');
  await layout();await pick('Place values','0');await apply();
  assert.deepEqual((await matrix()).slice(0,5),[
    ['Ticket sales',''],['Sum of Amount',''],['East','235'],['Opera','190'],['Floor','100']]);
  assert.deepEqual((await matrix()).slice(-2),[['Box office Sum of Amount','461'],['Box office Sum of Tickets','33']]);
  await roundTrip('Compact-first');
  await layout();await pick('Report layout','outline');await pick('Row subtotals','bottom');
  await pick('Place values','1');await apply();await roundTrip('Outline-measures');
},{offline:true});
