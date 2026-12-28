'use strict';
const fs=require('node:fs'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Iterative calculation, circular chains and workbook settings',async({p,run,assert,go,menu,press,exportFile,openFile})=>{
  const precision=await run(()=>['',' fullPrecision="1"',' fullPrecision="true"',' fullPrecision="0"',' fullPrecision="false"'].map(attr=>{
    const warnings=new Set();
    const xml=new DOMParser().parseFromString('<workbook><calcPr'+attr+'/></workbook>','application/xml');
    const options=readCalculation(xml,warnings);
    return [options?.precisionAsDisplayed===true,...warnings];
  }));
  const notice='Precision as displayed is on. Calculations use rounded values. Save a Khartoum backup before Excel export.';
  assert.deepEqual(precision,[[false],[false],[false],[true,notice],[true,notice]]);
  const summary=()=>run(()=>model.iterationReport);
  const cell=(i,y,x)=>run(([i,y,x])=>model.getCell(i,y,x)?.text,[i,y,x]);
  const open=()=>menu('Data','Calculation options…');
  const dialog=p.locator('dialog.calculation-panel');
  const get=label=>dialog.getByLabel(label,{exact:true});
  const choose=label=>dialog.getByRole('button',{name:label,exact:true}).click();
  await run(()=>{
    const data=sheet('Loop',[
      ['Starting value','1200'],['Rate','10%'],['Result','=(B1+B3*B2)'],['Check','=B3-B1-B3*B2'],
      ['Sequence','=SEQUENCE(1,3,B3)'],['Copy','=Other!A1'],['Limit','=Other!B1'],
      ['Increment','1'],['Saved counter','=IF(B8=0,B9,MIN(B9+B8,8))']
    ]);
    data.widths={0:182,1:161};data.styles.B3={numFmt:'0.00000'};
    loadBook({name:'Iterations',index:0,sheets:[data,sheet('Other',[['=MIN(3,Loop!B6+1)','=Loop!B6+20']])]});
  });
  assert.equal(await cell(0,3,2),'#CYCLE!');
  await open();
  await get('Enable iterative calculation').check();
  assert.equal(await get('Maximum iterations').inputValue(),'100');
  assert.equal(await get('Maximum change').inputValue(),'0.001');
  await get('Maximum change').fill('0.00000001');
  await choose('Apply');
  const report=await summary();
  assert.equal(report.status,1);assert.equal(report.members.length,4);
  assert.ok(Math.abs(+await cell(0,3,2)-1200/.9)<1e-7);
  assert.ok(Math.abs(+await cell(0,5,4)-1200/.9-2)<1e-7);
  assert.equal(await cell(0,6,2),'3');assert.equal(await cell(0,7,2),'23');assert.equal(await cell(0,9,2),'8');
  await run(()=>writeCells(()=>set(1,7,'0')));
  assert.equal(await cell(0,9,2),'8');
  await p.click('#calculation');
  assert.equal(await dialog.locator('.relation').count(),4);
  assert.match(await dialog.textContent(),/Converged/);
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-iterations.png'});
  await dialog.locator('.relation').filter({hasText:'Other'}).first().click();
  assert.equal(await run(()=>book.index),1);
  await run(()=>switchTo(0));
  const file=await exportFile('Excel workbook (.xlsx)');
  const xml=strFromU8(unzipSync(file)['xl/workbook.xml']);
  assert.match(xml,/iterate="1"/);assert.match(xml,/iterateCount="100"/);
  if(process.env.ITER_XLSX)fs.writeFileSync(process.env.ITER_XLSX,file);
  await openFile('Loops.xlsx',file);await p.waitForFunction(()=>book.name==='Loops');
  assert.equal(await cell(0,9,2),'8');
  assert.equal((await summary()).status,1);
  assert.equal(await run(()=>book.calculation.delta),1e-8);
  assert.equal(await run(()=>book.sheets.reduce((n,s)=>n+(s.iterationSeeds?.length||0),0)),4);
  await go('A1');await run(()=>shiftGrid('row',false));
  assert.equal(await cell(0,10,2),'8');
  await press('Control+z');assert.equal(await cell(0,9,2),'8');
  await open();await get('Restart circular formulas at zero').check();await choose('Apply');
  assert.equal(await cell(0,9,2),'0');
  await press('Control+z');assert.equal(await cell(0,9,2),'8');
  await run(()=>writeCells(()=>set(1,8,'=1-B9')));
  await open();await get('Maximum iterations').fill('5');await get('Restart circular formulas at zero').check();await choose('Apply');
  const state=await summary();
  assert.equal(state.status,0);assert.equal(state.passes,5);
  assert.equal(await cell(0,9,2),'1');
  assert.equal(await p.locator('#calculation').textContent(),'Did not converge');
  await press('F9');assert.equal(await cell(0,9,2),'0');
  await open();await get('Enable iterative calculation').uncheck();await choose('Apply');
  assert.equal(await cell(0,9,2),'#CYCLE!');
  assert.equal(await p.locator('#calculation').isVisible(),false);
});
