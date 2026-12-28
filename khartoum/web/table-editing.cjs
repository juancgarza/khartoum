require('./harness.cjs')('Table formula entry, structural edits and exceptions',async({p,assert,run,go,press,menu,click})=>{
  await run(()=>loadBook({name:'Entries',index:0,sheets:[
    sheet('Input',[['Item','Units','Unit price','Net','Tax'],['Hay','2','12.5'],['Feed','3','19'],['Bridle','1','60']]),
    sheet('Summary',[['=SUM(Orders[Net])','="Orders[Net]"']])
  ]}));
  await go('B3');await press('Control+t');
  assert.equal(await p.inputValue('[aria-label="Table range"]'),'A1:E4');
  await p.fill('[aria-label="Table name"]','Orders');
  await p.click('.table-panel .primary');
  await go('D2');await p.keyboard.type('=[@Un');
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-complete.png'});
  await press('Tab');
  assert.equal(await p.inputValue('#formula'),'=[@Units]');
  assert.equal(await p.locator('.reference').count(),1);
  await p.keyboard.type('*');await p.click('#cell-C2');
  assert.equal(await p.inputValue('#formula'),'=[@Units]*[@[Unit price]]');
  await press('Enter');
  assert.deepEqual(await run(()=>[valueAt(3,1),valueAt(3,2),valueAt(3,3),model.getCell(1,1,1).text]),['25','57','60','142']);
  await go('G1');await p.keyboard.type('=SUM(Ord');await press('Tab');
  assert.equal(await p.inputValue('#formula'),'=SUM(Orders[');
  await p.keyboard.type('Net');await press('Tab');
  assert.equal(await p.inputValue('#formula'),'=SUM(Orders[Net]');
  assert.equal(await p.locator('.reference').count(),3);
  await p.keyboard.type(')');await press('Enter');
  assert.equal(await run(()=>valueAt(6,0)),'142');
  await go('G2');await p.keyboard.type('=SUM(');
  await p.locator('#cell-B2').dragTo(p.locator('#cell-C4'));
  assert.equal(await p.inputValue('#formula'),'=SUM(Orders[[Units]:[Unit price]]');
  await p.keyboard.type(')');await press('Enter');
  assert.equal(await run(()=>valueAt(6,1)),'97.5');
  assert.deepEqual(await run(()=>[
    formulaCompletions('="Ord').length,formulaCompletions('=SUM([2]!Orders[Un').length,
    formulaCompletions('=SUM(Orders[[#Data],[Net')[0].text,
    formulaCompletions('=Orders[#H')[0].text,argumentAt('=SUM(Orders[[#Data],[Unit price]],B2',100),
    argumentAt('=SUM(Orders[[#Data],[Unit',100)
  ]),[0,0,'[[#Data],[Net]]','[#Headers]',['SUM',2],['SUM',1]]);
  await go('D3');await p.keyboard.type('42');await press('Enter');
  await go('D2');await p.keyboard.type('=[@Units]*[@[Unit price]]+1');await press('Enter');
  assert.deepEqual(await run(()=>[valueAt(3,1),raw(3,2),valueAt(3,3)]),['26','42','61']);
  // Deliberately clear the first calculated cell. It is a per-row exception.
  await go('D2');await press('Delete');
  await run(()=>loadBook(fromExcel(excelBytes(),'Reopened')));
  assert.deepEqual(await run(()=>[raw(3,1),raw(3,2),valueAt(3,3)]),['','42','61']);
  await go('A3');await run(()=>shiftGrid('row',false));
  assert.deepEqual(await run(()=>[current().tables[0].range,raw(3,2),raw(3,3)]),[[0,0,4,4],'=[@Units]*[@[Unit price]]+1','42']);
  await go('C2');await run(()=>shiftGrid('column',false));
  assert.deepEqual(await run(()=>[raw(2,0),raw(3,0),raw(4,2),current().tables[0].range]),['Column3','Unit price','=[@Units]*[@[Unit price]]+1',[0,0,5,4]]);
  await go('C1');await p.keyboard.type('A1');await press('Enter');
  await go('C2');await p.keyboard.type('5');await press('Enter');
  await go('H4');await p.keyboard.type('=SUM(Orders[A1])');await press('Enter');
  assert.deepEqual(await run(()=>[valueAt(7,3),translated(raw(7,3),1,1)]),['5','=SUM(Orders[A1])']);
  await go('C2');await run(()=>shiftGrid('column',true));
  assert.equal(await run(()=>raw(6,3)),'=SUM(#REF!)');
  await press('Control+z');assert.equal(await run(()=>valueAt(7,3)),'5');
  await go('A1');await assert.rejects(run(()=>shiftGrid('row',true)),/header/);
  assert.equal(await run(()=>raw(0,0)),'Item');
  const clone=await run(()=>{
    const next=duplicateTableSheet(current(),'Another');
    add(next);
    return [current().tables[0].name,raw(7,0),raw(7,3),book.sheets[1].rows[0][1]];
  });
  assert.deepEqual(clone,['Orders_1','=SUM(Orders_1[Net])','=SUM(Orders_1[A1])','="Orders[Net]"']);
  await run(()=>loadBook({name:'Without headers',index:0,sheets:[
    sheet('Cells',[['2','=A1*G1','','','','','4'],['3','=A2*G1'],[],['=SUM(B1:B2)']])
  ]}));
  await go('A1:B2');await menu('Insert','Table…');
  await p.getByLabel('My table has headers').uncheck();await p.click('.table-panel .primary');
  assert.deepEqual(await run(()=>[raw(0,0),raw(1,0),raw(1,1),raw(1,2),raw(0,3),valueAt(0,3)]),
    ['Column1','Column2','=A2*G1','=A3*G1','=SUM(B2:B3)','20']);
  await press('Control+z');assert.equal(await run(()=>raw(1,0)),'=A1*G1');
  await press('Control+y');assert.equal(await run(()=>raw(1,1)),'=A2*G1');
  await run(()=>writeCells(()=>set(2,0,'Total')));
  assert.equal(await run(()=>current().tables[0].columns[2].name),'Total');
  await go('C2');await menu('Data','Calculated column…');
  await p.fill('[aria-label="Column formula"]','=[@Column1]+[@Column2]');
  await click('Fill column');
  assert.deepEqual(await run(()=>[valueAt(2,1),valueAt(2,2)]),['10','15']);
  await go('A2');await menu('Data','Table settings…');
  await p.getByRole('checkbox',{name:'Totals row'}).check();await p.click('.table-panel .primary');
  assert.match(await p.textContent('dialog .problem'),/A4 contains data/);
  await p.getByRole('checkbox',{name:'Totals row'}).uncheck();
  await p.fill('[aria-label="Table name"]','Products');
  await p.click('.table-panel .primary');
  assert.equal(await run(()=>current().tables[0].name),'Products');
},{offline:true});
