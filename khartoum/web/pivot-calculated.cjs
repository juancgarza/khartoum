'use strict';
const fs=require('node:fs');
const {execFileSync}=require('node:child_process');
require('./harness.cjs')('Calculated fields, field filters, report formulas, drill-down and native Excel cache',
async({p,assert,run,go,menu,press,exportFile,openFile})=>{
  await run(()=>{
    loadBook({name:'Purse',index:0,sheets:[sheet('Races',[
      ['Team','Round','Gross',"Agent's cost"],
      ['Alpha','March','100','90'],['Alpha','April','20','5'],
      ['Beta','March','60','12'],['Beta','April','90','55'],['Gamma','March','8','6']
    ])]});
    createTable([0,0,3,5],'Starts');
  });
  await go('A1');await menu('Data','Pivot table…');
  const ui=p.locator('.pivot-editor'),editor=p.locator('.pivot-calculation'),filters=p.locator('.pivot-filter-panel');
  const get=(label,parent=ui)=>parent.getByLabel(label,{exact:true});
  const button=(label,parent=ui)=>parent.getByRole('button',{name:label,exact:true});
  const checkMobile=async(dlg,name)=>{
    await p.setViewportSize({width:390,height:844});
    assert.ok(await dlg.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
    if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-'+name+'-mobile.png'});
    await p.setViewportSize({width:1320,height:884});
  };
  const add=()=>button('Calculated field…').click(),save=()=>button('Add',editor).click();
  await get('Value field').selectOption('2');
  await add();
  const name=get('Field name',editor),expr=get('Field formula',editor),field=get('Insert a field',editor);
  await name.fill('Gross profit');
  await expr.fill('=A1-Gross');await save();
  assert.match(await editor.locator('.problem').textContent(),/cell addresses/);
  await expr.fill('=Gross-');await field.selectOption("Agent's cost");await button('Insert field',editor).click();
  assert.equal(await expr.inputValue(),"=Gross-'Agent''s cost'");
  await button('Check formula',editor).click();
  assert.match(await editor.locator('.pivot-result').textContent(),/110/);
  await save();
  assert.ok(await get('Summarize by 2').isDisabled());
  await add();await name.fill('Margin');await expr.fill("=IFERROR('Gross profit'/Gross,0)");
  await get('Number format',editor).selectOption('0.0%');
  await button('Check formula',editor).click();
  await editor.locator('.pivot-result b').waitFor();
  assert.match(await editor.locator('.pivot-result').textContent(),/39.6%/);
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-pivot-calc.png'});
  await checkMobile(editor,'pivot-calc');
  await save();
  await button('Gross profit').click();await name.fill('Net gain');await button('Save',editor).click();
  assert.match(await ui.locator('.pivot-calc-list').textContent(),/'Net gain'/);
  await button('Field filter…').click();
  await get('Condition',filters).selectOption('valueGreaterThan');
  await get('Filter value',filters).fill('100');
  await button('Apply',filters).click();
  await button('Preview').click();assert.equal(await ui.locator('.problem').textContent(),'');
  await p.waitForFunction(()=>document.querySelector('.pivot-preview .summary-sample')?.textContent.includes('40.0%'));
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-pivot-calculated.png'});
  await checkMobile(ui,'pivot-calculated');
  await button('Create').click();
  const results=async()=>{
    const data=await run(()=>[current().name,seq(3).map(j=>[valueAt(0,j+1),+valueAt(1,j+1),+valueAt(2,j+1),+valueAt(3,j+1)]),
      styleAt(3,3).numFmt,raw(3,3)]);
    assert.equal(data[0],'Pivot');assert.equal(data[2],'0.0%');assert.match(data[3],/IFERROR/);
    for(const [j,expected] of [['Alpha',120,25,25/120],['Beta',150,83,83/150],['Grand total',270,108,.4]].entries()){
      assert.deepEqual(data[1][j].slice(0,3),expected.slice(0,3));
      assert.ok(Math.abs(data[1][j][3]-expected[3])<1e-12);
    }
  };
  await results();
  await run(()=>writeCells(()=>{set(5,0,'=GETPIVOTDATA("Margin",A1)');set(5,1,'=GETPIVOTDATA("Net gain",A1,"Team","Alpha")')}));
  assert.deepEqual(await run(()=>[valueAt(5,0),valueAt(5,1)]),['0.4','25']);
  await go('D4');await menu('Data','Show details');
  assert.equal(await run(()=>current().rows.length),5);
  await press('Control+z');await results();
  await go('D3');await menu('Data','Edit pivot table…');await button('Field filter…').click();
  await get('Beta',filters).uncheck();await button('Apply',filters).click();await button('Refresh').click();
  assert.deepEqual(await run(()=>[valueAt(0,2),+valueAt(2,2)]),['Grand total',25]);
  await press('Control+z');await results();
  const file=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Calculated.xlsx',file);
  if(process.env.OPENPYXL)execFileSync('python3',['-c',String.raw`
import sys,openpyxl
from io import BytesIO
book=openpyxl.load_workbook(BytesIO(sys.stdin.buffer.read()),data_only=True)
p=book['Pivot']._pivots[0]
assert len(p.pivotFields)==len(p.cache.cacheFields)==6 and len(p.dataFields)==3
assert [f.databaseField for f in p.cache.cacheFields[-2:]]==[False,False]
assert p.cache.cacheFields[-2].formula=="Gross-'Agent''s cost'"
assert p.cache.cacheFields[-1].formula=="IFERROR('Net gain'/Gross,0)"
assert not p.pivotFields[-1].dragToRow and p.pivotFields[-1].dataField
assert len(p.cache.records.r)==5 and len(p.cache.records.r[0]._fields)==4
assert p.filters[0].type=='valueGreaterThan'
assert book['Pivot']['D4'].value==0.4
`],{input:file});
  await openFile('Calculated.xlsx',file);
  await p.waitForFunction(()=>book.name==='Calculated');
  await go('Pivot!D4');await results();
  assert.equal(await run(()=>selectedPivot().calculated[0].name),'Net gain');
  await menu('Data','Recalculate pivot values');await results();
  await go('Races!C2');await run(()=>writeCells(()=>set(2,1,'150')));
  await go('Pivot!D4');
  assert.equal(await run(()=>+valueAt(5,1)),75);
  assert.ok(Math.abs(+await run(()=>valueAt(5,0))-158/320)<1e-12);
  await menu('Data','Refresh pivot table');
  assert.equal(await run(()=>+valueAt(2,3)),158);
  const invalid=await run(()=>['=Profit*2','WEBSERVICE("x")','[Book]Sheet!A1','1+','42,A1','SUM(Gross))','A1','Foo'].map(formula=>{
    try{calculatedFields(['Gross'],[{name:'Profit',formula}]);return false}catch{return true}
  }));
  assert.ok(invalid.every(Boolean));
});
