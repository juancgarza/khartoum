const {studioTools}=require('./studio-harness.cjs');
const {unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Table dropdowns, macro preview, SQL and localized dates',async ctx=>{
  const {p,assert,run,press,go,menu,click}=ctx;
  await run(()=>{
    loadBook({name:'Stable ledger',index:0,sheets:[
      sheet('Orders',[['Title'],[],['','Item','Qty','Price','Total'],['','Feed','4','5'],['','Brush','2','7']]),
      sheet('Lookup',[['=SUM(Orders[Total])','=COUNTA(Orders[Item])','=MONTH("03/08/2025")']])
    ]});
    createTable([1,2,4,4],'Orders');
  });
  await go('G4:G8');await menu('Data','Data validation…');
  await p.selectOption('[aria-label="Validation type"]','range');
  await p.fill('[aria-label="List source"]','Orders[Item]');await click('Add rule');
  const choices=()=>run(()=>choicesFor(current().validations[0]));
  assert.deepEqual(await choices(),['Feed','Brush']);
  await run(()=>writeCells(()=>{set(1,5,'Bit');set(2,5,'1');set(3,5,'20')}));
  assert.deepEqual(await choices(),['Feed','Brush','Bit']);
  const script='FILL E4:E6 =[@Qty]*[@Price]\nSET B3 Product\nASSERT =SUM(Orders[Total])=54\nASSERT =COUNTA(Orders[Product])=3';
  assert.deepEqual(await run(script=>{
    const {count,next}=stageMacro(script);
    return [count,raw(1,2),raw(4,3),next.sheets[1].rows[0][1],next.sheets[0].validations[0].source];
  },script),[5,'Item','','=COUNTA(Orders[Product])','Orders[Product]']);
  await run(script=>applyMacro(script),script);
  assert.deepEqual(await choices(),['Feed','Brush','Bit']);
  assert.deepEqual(await run(()=>[valueAt(4,3),valueAt(4,4),current().tables[0].columns[3].formula]),['20','14','=[@Qty]*[@Price]']);
  await press('Control+z');
  assert.equal(await run(()=>raw(1,2)),'Item');
  await press('Control+y');
  await assert.rejects(run(()=>applyMacro('SET C3 Product')),/unique/);
  assert.equal(await run(()=>raw(2,2)),'Qty');
  await run(()=>writeCells(()=>{set(1,6,'Hay');set(2,6,'2');set(3,6,'3')}));
  await go('C5');await menu('Data','Show totals row');
  assert.equal(await run(()=>valueAt(4,7)),'60');
  await run(()=>applyMacro('SET E8 =MAX(Orders[Total])\nASSERT E8 20'));
  assert.equal(await run(()=>current().tables[0].columns[3].totalFormula),'=MAX(Orders[Total])');
  const xlsx=Uint8Array.from(await run(()=>Array.from(excelBytes())));
  const validation=strFromU8(unzipSync(xlsx)['xl/worksheets/sheet1.xml']);
  assert.match(validation,/<formula1>INDIRECT\("Orders\[Product\]"\)<\/formula1>/);
  await run(()=>loadBook(fromExcel(excelBytes(),'Updated')));
  assert.deepEqual(await choices(),['Feed','Brush','Bit','Hay']);
  await go('B3');await assert.rejects(run(()=>shiftGrid('column',true)),/dependent dropdown/);
  await go('B4');await run(()=>shiftGrid('row',false));
  assert.equal(await run(()=>current().validations[0].source),'Orders[Product]');
  await press('Control+z');
  assert.equal(await run(()=>model.getCell(1,1,3).text),'3');
  await menu('Data','Date & region…');await p.getByLabel('Text date order').selectOption('DMY');await click('Recalculate');
  assert.equal(await run(()=>model.getCell(1,1,3).text),'8');
  await press('Control+z');assert.equal(await run(()=>model.getCell(1,1,3).text),'3');
  await press('Control+y');assert.equal(await run(()=>JSON.parse(serializeBook()).dateOrder),'DMY');
  // A table can have the same name as a sheet. The old SQL query stays
  // valid and a deterministic alias gives just the calculated data rows.
  assert.deepEqual(await run(()=>queryTables().map(t=>t.table)),['Orders','Lookup','Orders_table']);
  const stats=await run(async()=>(await databaseCall('sheets','query',
    {sql:'SELECT SUM(Total), COUNT(*), MAX(Price) FROM Orders_table'})).rows);
  assert.deepEqual(stats,[[60,4,20]]);
  await go('D5');await menu('Data','Query table…');
  const {results,label,shot}=studioTools(ctx);
  assert.deepEqual(await results(),[['Feed','4','5','20'],['Brush','2','7','14'],['Bit','1','20','20'],['Hay','2','3','6']]);
  assert.match(await label('SQL statement').inputValue(),/FROM "Orders_table"/);
  await shot('named-table');
},{offline:true});
