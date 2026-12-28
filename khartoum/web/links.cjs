require('./harness.cjs')('Local workbook link previews, repair, isolation and undo',async({p,assert,run,menu,press})=>{
  await run(()=>{
    loadBook({name:'External formulas',index:0,sheets:[
      sheet('Log',[['Qty','Price','Amount'],['3','5'],['2','7']]),
      sheet('Summary',[
        ['=SUM([1]!Orders[Qty],[1]!Orders[Price])','=SUM([2]!Orders[Qty])','="[1]!Orders[Qty]"'],
        ["='[1]Other store'!$C$2+[1]Log!C3","=SUM('[1]Other store'!C2:C3)"]
      ]),sheet("South's store",[['Quantity','Price','Amount'],['10','10','100'],['20','3','60']])
    ],names:[{name:'Outside',formula:'[1]!Orders[Price]'}]});
    const t=createTable([0,0,2,2],'Orders');
    change(()=>fillTableColumn(t,2,'=[1]!Orders[@Qty]*[1]!Orders[@Price]'));
    change(()=>{rewriteTable(t,'rename','LocalOrders');t.name='LocalOrders'});
    createTable([5,0,6,2],'Incomplete');
  });
  assert.deepEqual(await run(()=>[raw(2,1),current().tables[0].columns[2].formula,book.names[0].formula,
    translated('=[1]Log!B3+[1]!Orders[A1]',1,2),renameReferences('=[1]Log!A1+Log!A1','Log','Sheet')]),
    ['=[1]!Orders[@Qty]*[1]!Orders[@Price]','=[1]!Orders[@Qty]*[1]!Orders[@Price]','[1]!Orders[Price]',
      '=[1]Log!C5+[1]!Orders[A1]','=[1]Log!A1+Sheet!A1']);
  await menu('Data','Workbook links…');
  const from=p.getByLabel('Workbook link',{exact:true}),to=p.getByLabel('Local source');
  const submit=p.locator('.link-panel .primary');
  assert.equal(await from.locator('option').count(),4);
  assert(await submit.isDisabled());
  assert(await to.locator('option[value="Incomplete"]').isDisabled());
  await to.selectOption('LocalOrders');
  assert.equal(await p.locator('.link-examples .after').first().textContent(),'=LocalOrders[@Qty]*LocalOrders[@Price]');
  assert.equal(await run(()=>raw(2,1)),'=[1]!Orders[@Qty]*[1]!Orders[@Price]');
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-links.png'});
  await submit.click();
  const state=()=>run(()=>[raw(2,1),valueAt(2,1),valueAt(2,2),current().tables[0].columns[2].formula,
    ...book.sheets[1].rows[0],model.getCell(1,1,1).text,book.names[0].formula,workbookLinkGroups().length]);
  const result=['=LocalOrders[@Qty]*LocalOrders[@Price]','15','14','=LocalOrders[@Qty]*LocalOrders[@Price]',
    '=SUM(LocalOrders[Qty],LocalOrders[Price])','=SUM([2]!Orders[Qty])','="[1]!Orders[Qty]"','17','LocalOrders[Price]',3];
  assert.deepEqual(await state(),result);
  await press('Control+z');
  assert.equal((await state())[0],'=[1]!Orders[@Qty]*[1]!Orders[@Price]');
  await press('Control+y');
  assert.deepEqual(await state(),result);
  for(const [source,destination] of [['Other store',"South's store"],['Log','Log']]){
    await menu('Data','Workbook links…');
    const key=await from.locator('option',{hasText:source}).getAttribute('value');
    await from.selectOption(key);await to.selectOption(destination);await submit.click();
  }
  assert.deepEqual(await run(()=>[...book.sheets[1].rows[1],model.getCell(1,2,1).text,model.getCell(1,2,2).text]),
    ["='South''s store'!$C$2+Log!C3","=SUM('South''s store'!C2:C3)",'114','160']);
  assert.deepEqual(await run(()=>{
    const next=fromExcel(excelBytes(),'Round trip');
    loadBook(next);
    return [workbookLinkGroups().length,book.sheets[1].rows[0][1],raw(2,1)];
  }),[1,'=SUM([2]!Orders[Qty])','=LocalOrders[@Qty]*LocalOrders[@Price]']);
},{offline:true});
