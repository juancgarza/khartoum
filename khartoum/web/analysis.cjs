require('./harness.cjs')('Data tools, filters, validation and pivot',async({p,assert,run,go,press,menu,click})=>{
  await run(()=>loadBook({name:'Sales',index:0,sheets:[
    sheet("Q3's details",[['Animal','Place','Sales','Tax'],['Cat','UK','5','=C2*0.2'],['Dog','UK','6','=C3*0.2'],['Cat','US','15','=C4*0.2'],['Cat','UK','25','=C5*0.2']]),
    sheet('Regions',[['Choices'],['UK'],['US']])
  ]}));
  await go('A1:C5');
  await menu('Data','Pivot table…');
  await p.selectOption('select[aria-label="Column field"]','1');await click('Create');
  assert.deepEqual(await run(()=>values),[
    ['Animal','UK','US','Grand total'],['Cat','30','15','45'],['Dog','6','','6'],['Grand total','36','15','51']]);
  // An absent combination is blank. An existing combination summing to zero is numeric.
  await run(()=>{switchTo(0);writeCells(()=>set(2,2,'0'));switchTo(2)});
  assert.deepEqual(await run(()=>[valueAt(1,2),valueAt(2,2)]),['0','']);
  await run(()=>{switchTo(0);writeCells(()=>{set(2,2,'6');set(2,1,'15');set(0,5,'Bird');set(1,5,'US');set(2,5,'14');set(3,5,'=C6*0.2')});switchTo(2)});
  assert.equal(await run(()=>valueAt(3,3)),'61');
  await menu('Data','Refresh pivot table');
  assert.deepEqual(await run(()=>values.at(-1)),['Grand total','46','29','75']);
  await menu('Data','Edit pivot table…');await p.selectOption('select[aria-label="Summarize by"]','AVERAGE');await click('Refresh');
  assert.equal(await run(()=>valueAt(3,4)),'15');
  await run(()=>switchTo(0));await go('B2:B6');await menu('Data','Data validation…');
  await p.selectOption('select[aria-label="Validation type"]','range');
  await p.fill('.panel input[aria-label="List source"]','Regions!A2:A3');await click('Add rule');
  await go('B2');await p.keyboard.type('Elsewhere');await press('Enter');
  assert.equal(await run(()=>raw(1,1)),'UK');
  assert.match(await p.textContent('#toast'),/Invalid value/);
  await run(()=>{switchTo(1);writeCells(()=>set(0,2,'FR'));switchTo(0)});
  await p.click('#cell-B2 .dropdown');await click('FR');assert.equal(await run(()=>raw(1,1)),'FR');
  await run(()=>{switchTo(1);writeCells(()=>set(0,2,'US'));switchTo(0);writeCells(()=>set(1,1,'UK'))});
  await go('E2:E6');await menu('Insert','Checkbox');await p.click('#cell-E2 input');assert.equal(await run(()=>raw(4,1)),'TRUE');
  await press('Space');assert.equal(await run(()=>raw(4,1)),'FALSE');
  await go('C2:C6');await menu('Data','Data validation…');await p.selectOption('select[aria-label="Validation type"]','whole');
  await p.fill('.panel input[placeholder="Minimum"]','0');await p.fill('.panel input[placeholder="Maximum"]','100');await click('Add rule');
  await run(()=>{select(2,1);attempt(()=>pasteExternal('90\n1000'))});
  assert.equal(await run(()=>raw(2,1)),'15');
  await go('A1');await p.click('#quickfilter');await click('Clear');await p.locator('.filter-list label',{hasText:'Cat'}).click();await click('Apply');
  assert.deepEqual(await run(()=>gridState.filters),[0,1,3,4]);
  await go('C1');await p.click('#quickfilter');await p.selectOption('[aria-label="Filter by"]','gt');await p.fill('[aria-label="Criteria"]','20');await click('Apply');
  assert.deepEqual(await run(()=>gridState.filters),[0,4]);
  await run(()=>{select(5,1);select(5,5,true);fillSelection('1')});
  assert.deepEqual(await run(()=>[raw(5,1),raw(5,4),raw(5,5)]),['','1','']);
  await menu('Data','Clear filters (2)');
  await go('A1:D6');await menu('Data','Sort range…');await click('Add sort column');
  await p.locator('.levels select[aria-label="Sort column"]').nth(1).selectOption('2');
  await p.locator('.levels select[aria-label="Direction"]').nth(1).selectOption('-1');await click('Sort');
  assert.deepEqual(await run(()=>[raw(0,1),raw(0,2),raw(2,2),raw(3,2),valueAt(3,2)]),['Bird','Cat','25','=C3*0.2','5']);
  await go('A1:D6');await menu('Data','Remove duplicates…');
  for(const i of [1,2,3])await p.locator('.filter-list input').nth(i).uncheck();
  await click('Remove');
  assert.deepEqual(await run(()=>[raw(0,3),raw(0,4),raw(3,3)]),['Dog','','=C4*0.2']);
  await go('G1');await run(()=>writeCells(()=>{set(6,0,'"Tan, red",4');set(6,1,'Black,3')}));
  await go('G1:G2');await menu('Data','Split text to columns…');await click('Split');
  await p.locator('dialog.text-import[open]').waitFor({state:'hidden'});
  assert.deepEqual(await run(()=>[raw(6,0),raw(7,0),raw(7,1)]),['Tan, red','4','3']);
  await p.reload();
  assert.deepEqual(await run(()=>[current().validations.length,styleAt(4,1).checkbox,raw(4,1)]),[2,true,'FALSE']);
});
