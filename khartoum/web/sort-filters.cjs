'use strict';
const test=require('./harness.cjs');
const fs=require('node:fs');
test('Horizontal and custom sorts, saved filters and recalculated subtotals',async({p,run,go,assert,press,menu,click})=>{
  await p.waitForFunction(()=>window.khartoumReady);
  const shot=async key=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-sorting-'+key+'.png'})};
  const input=name=>p.getByLabel(name,{exact:true});
  const totals=()=>run(()=>[valueAt(4,0),valueAt(5,0),Array.from(model.filteredRows[0])]);
  const save=async(name='')=>{
    const result=await run(()=>{
      const bytes=excelBytes(),next=fromExcel(bytes,'Reopened');
      loadBook(next);return {bytes:toBase64(bytes),warnings:book.importWarnings||[]};
    });
    assert.deepEqual(result.warnings,[]);
    if(name&&process.env.SORT_DIR)fs.writeFileSync(process.env.SORT_DIR+'/'+name+'.xlsx',Buffer.from(result.bytes,'base64'));
  };
  await run(()=>{
    const rows=[['Order','Units','Priority','Received','=SUBTOTAL(9,B2:B7)','=AGGREGATE(9,4,B2:B7)'],
      ['Z-1','10','Low','=DATE(2023,1,1)'],['A-2','15','High','=DATE(2023,12,15)'],
      ['Z-5','20','High','=DATE(2024,1,1)'],['B-3','20','Normal','=DATE(2024,1,2)'],
      ['A-1','40','Low','=DATE(2025,3,5)'],['B-8','14','Normal','=DATE(2025,5,3)']];
    const s=sheet('Queue',rows);s.autoFilter=[0,0,3,6];
    s.styles.A2=s.styles.A3={bg:'#112233'};s.styles.A5={color:'#cc8888'};
    s.notes={A3:'Leave at gate'};loadBook({name:'Clinic',sheets:[s],index:0});
  });
  await go('B1');await p.click('#quickfilter');await input('Filter by').selectOption('gte');await input('Criteria').fill('15');
  await input('Combine criteria').selectOption('and');await input('Second condition').selectOption('lte');await input('Second value').fill('20');
  await shot('range');await click('Apply');
  assert.deepEqual(await totals(),['55','55',[1,5,6]]);
  await save('range');assert.deepEqual(await totals(),['55','55',[1,5,6]]);
  await run(()=>updateFilter(1,{op:'topPercent',text:'25'}));assert.equal((await totals())[0],'80');
  await save('top');assert.equal((await totals())[0],'80');
  await run(()=>updateFilter(1,{op:'belowAverage'}));assert.equal((await totals())[0],'39');
  await save('average');assert.equal((await totals())[0],'39');
  await run(()=>clearFilters());
  await go('D1');await p.click('#quickfilter');await input('Filter by').selectOption('dates');
  await input('Date groups').fill('2023, 2025-03, 2024-01-02');await click('Apply');
  assert.deepEqual(await totals(),['85','85',[3,6]]);
  await save('dates');assert.equal((await totals())[0],'85');
  await run(()=>{clearFilters();updateFilter(0,{op:'matches',text:'?-1',or:true,other:{op:'begins',text:'B-'}})});
  assert.equal((await totals())[0],'84');
  await save('wild');assert.equal((await totals())[0],'84');
  assert.deepEqual(await run(()=>[wildcardTest('Te?t~~*~*')('test~cam*'),wildcardTest('??')('A😀'),wildcardTest('x*z')('x')]),[true,true,false]);
  await run(()=>updateFilter(0,{op:'cellColor',color:'#112233'}));assert.equal((await totals())[0],'25');
  await save('color');assert.equal((await totals())[0],'25');
  // Filter state saved prior to an edit is authoritative until Reapply.
  await run(()=>{
    updateFilter(0,{op:'begins',text:'Z'});
    const files=unpackWorkbook(excelBytes()),path='xl/worksheets/sheet1.xml',xml=xmlPart(files,path);
    for(const row of descendants(xml,'row'))row.removeAttribute('hidden');
    savePart(files,path,xml);loadBook(fromExcel(Codec.zipSync(files),'Edited'));
  });
  assert.deepEqual(await totals(),['119','119',[]]);
  await save('stale');assert.deepEqual(await totals(),['119','119',[]]);
  await menu('Data','Reapply filters');assert.deepEqual(await totals(),['30','30',[2,4,5,6]]);
  await menu('Data','Clear filters (1)');await go('A1:D7');await menu('Data','Sort range…');
  await input('Sort column').selectOption('2');await input('Sort on').selectOption('custom');
  await input('Custom list').fill('High, Normal, Low');await click('Add sort column');
  await input('Sort column').nth(1).selectOption('1');await input('Direction').nth(1).selectOption('-1');
  await shot('custom');await click('Sort');
  const labels=()=>run(()=>seq(6).map(i=>valueAt(0,i+1)));
  assert.deepEqual(await labels(),['Z-5','A-2','B-3','B-8','A-1','Z-1']);
  assert.equal(await run(()=>current().notes.A3),'Leave at gate');
  await save('sort');assert.equal(await run(()=>current().sortState.keys[0].list),'High,Normal,Low');
  await run(()=>writeCells(()=>set(1,2,'25')));await menu('Data','Reapply sort');
  assert.equal((await labels())[0],'A-2');assert.equal(await run(()=>current().notes.A2),'Leave at gate');
  await run(()=>sortRecords([0,1,3,6],[{x:0,by:'cellColor',color:'#112233',order:1}]));
  assert.deepEqual((await labels()).slice(0,2),['A-2','Z-1']);await save('sort-color');
  await run(()=>{select(0,0);shiftGrid('column',false)});
  assert.deepEqual(await run(()=>current().sortState.keys[0].range),[1,1,1,6]);
  await run(()=>{
    const s=sheet('Dates',[['Quarter','D','B','A','C'],['Revenue','15','5','10','2'],['Gain','=B2*2','=C2*2','=D2*2','=E2*2']]);
    s.notes={C1:'Review'};s.styles.C2={bold:true};loadBook({name:'Order',sheets:[s],index:0});
  });
  await go('A1:E3');await menu('Data','Sort range…');await input('Sort orientation').selectOption('across');
  await input('Sort row').selectOption('0');await input('Case sensitive').check();
  await p.setViewportSize({width:390,height:830});await shot('across');
  assert(await p.locator('dialog.sort-panel').evaluate(d=>d.scrollWidth<=d.clientWidth+1));
  await click('Sort');
  assert.deepEqual(await run(()=>[...seq(5).map(i=>valueAt(i,0)),raw(1,2),valueAt(1,2),current().notes.C1,styleAt(2,1).bold]),
    ['Quarter','A','B','C','D','=B2*2','20','Review',true]);
  await save('across');
  assert.deepEqual(await run(()=>[current().sortState.sensitive,current().sortState.across,current().sortState.keys[0].range]),[true,true,[1,0,4,0]]);
});
