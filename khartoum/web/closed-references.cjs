'use strict';
const Excel=require('exceljs');
require('./harness.cjs')('Closed workbook references · criteria errors, clock inputs, grouped import differences and offline round trip',
async({p,run,assert,openFile,exportFile,click,press})=>{
  const wb=new Excel.Workbook(),tab=wb.addWorksheet('Test'),data=wb.addWorksheet('Data');
  data.addRows([[1,4],[2,6]]);
  const closed={error:'#VALUE!'},unknown={error:'#REF!'};
  const formulas=[
    ['COUNTIF([1]Data!A1:A2,1)',closed],['COUNTIFS([1]Data!A1:A2,1)',closed],
    ['SUMIF([1]Data!A1:A2,1,[1]Data!B1:B2)',closed],["SUMIFS('[1]Data'!B1:B2,'[1]Data'!A1:A2,1)",closed],
    ["COUNTBLANK('[2]Other book'!B1:B2)",closed],['SUM([1]Data!A1:A2)',unknown],
    ['IFERROR(COUNTBLANK([1]Data!A1:A2),9)',9],['SUMIF(Data!A1:A2,1,Data!B1:B2)',4],
    ['MONTH("March"&0)',3],['YEAR("March"&0)',2000],['YEAR(DATEVALUE("12/99"))',1999],
    ['COUNTBLANK(Data!A1:A2)',0],['SUMIFS(Data!B1:B2,Data!A1:A2,2)',6],
    ['COUNTIF(Data!A1:A2,"[1]Data!A1:A2")',0],['IF(FALSE,[1]Data!A1,74)',74],
    ['VLOOKUP(A8,[1]Data!A:B,2,FALSE)',unknown],['A16*2',unknown]
  ];
  for(const [i,[formula,result]] of formulas.entries())
    tab.getCell(i+1,1).value={formula,result:i>=15?321987:result};
  const network=[];p.on('request',r=>{if(/^https?:/i.test(r.url()))network.push(r.resourceType())});
  const open=async(name,bytes)=>{
    await openFile(name+'.xlsx',bytes);
    await p.waitForFunction(name=>book.name===name&&importBaselines.has(importChecks.get(book)),name);
  };
  const check=()=>run(()=>{
    const reader=agentSession({formulas:true});
    return {values:Array.from({length:17},(_,j)=>model.getCell(0,j+1,1)?.text),
      errors:reader.call('trace_issues'),saved:reader.call('trace_issues',{basis:'saved'}),links:reader.call('check_links')};
  });
  await open('Closed',await wb.xlsx.writeBuffer());
  const original=await run(()=>serializeBook());
  const r=await check();
  assert.deepEqual(r.values,formulas.map(([,result])=>String(result.error??result)));
  assert.equal(r.saved.checked,17);assert.equal(r.saved.issues,2);assert.equal(r.saved.groups,1);
  assert.deepEqual(r.saved.items[0].path,['Test!A16','Test!A17']);
  assert.equal(r.saved.items[0].external,true);assert.equal(r.saved.items[0].fn,'VLOOKUP');
  assert.doesNotMatch(JSON.stringify([r.errors,r.saved]),/321987|Other book|Data!|\[1\]/);
  assert.equal(r.errors.issues,8);
  assert(r.links.total>=7);
  await p.click('#file');await click('Workbook import…');await click('Review saved results');
  await p.getByRole('button',{name:'Trace saved differences…'}).click();
  const desk=p.locator('.agent-workbench[open]');
  assert.equal(await desk.getByLabel('Issues to trace').inputValue(),'saved');
  await desk.getByRole('button',{name:'Allow formula access and trace'}).click();
  await desk.locator('.it-summary').filter({hasText:'2 differences in 1 group'}).waitFor();
  assert.doesNotMatch(await desk.innerText(),/321987|Other book|Data!|\[1\]/);
  await press('Escape');assert.equal(await run(()=>serializeBook()),original);
  const bytes=await exportFile('Excel workbook (.xlsx)');
  await open('Reopened',bytes);
  const back=await check();
  assert.deepEqual(back.values,r.values);assert.equal(back.saved.checked,17);assert.equal(back.saved.issues,0);
  assert.equal(back.links.total,r.links.total);assert.deepEqual(network,[]);
},{offline:true});
