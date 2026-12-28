require('./harness.cjs')('Live PivotTables, named tables and GETPIVOTDATA',async({p,assert,run,go,menu,press})=>{
  await run(()=>{
    loadBook({name:'Supply',index:0,sheets:[sheet('Stock',[
      ['Product','Branch','Sales','Team'],
      ['Rope','East','50','Horses'],['Hay','West','15','Horses'],
      ['Hay','East','30','Horses'],['Rope','West','20','Cattle']
    ])]});
    createTable([0,0,3,4],'Orders',{totals:true});
  });
  await go('B2');await menu('Data','Pivot table…');
  await p.getByLabel('Column field',{exact:true}).selectOption('1');
  await p.getByLabel('Value field',{exact:true}).selectOption('2');
  await p.locator('.panel .primary').click();
  assert.deepEqual(await run(()=>values),[
    ['Product','East','West','Grand total'],['Rope','50','20','70'],
    ['Hay','30','15','45'],['Grand total','80','35','115']]);
  assert.match(await run(()=>raw(1,2)),/^=IF\(COUNTIFS\(Orders\[Product\],\$A3,Orders\[Branch\],B\$1\),SUMIFS\(Orders\[Sales\],Orders\[Product\]/);
  await go('F1');await p.keyboard.type('=');await p.click('#cell-B3');
  assert.equal(await p.inputValue('#formula'),'=GETPIVOTDATA("Sales",$A$1,"Product","Hay","Branch","East")');
  await press('Enter');assert.equal(await run(()=>valueAt(5,0)),'30');
  await go('F2');await p.keyboard.type('=');await p.click('#cell-D4');await press('Enter');
  assert.equal(await run(()=>raw(5,1)),'=GETPIVOTDATA("Sales",$A$1)');
  await menu('Data','Use direct pivot references');
  await go('F3');await p.keyboard.type('=');await p.click('#cell-D4');await press('Enter');
  assert.equal(await run(()=>raw(5,2)),'=D4');
  await menu('Data','Generate GETPIVOTDATA');
  await run(()=>switchTo(0));
  await go('G2');await p.keyboard.type('=');await p.click('#tabs button:nth-child(2)');await p.click('#cell-C4');await press('Enter');
  assert.deepEqual(await run(()=>[book.index,raw(6,1),valueAt(6,1)]),[0,'=GETPIVOTDATA("Sales",Pivot!$A$1,"Branch","West")','35']);
  await run(()=>{
    writeCells(()=>set(2,3,'45'));
    const table=tableAt(1,2);
    addTableRow(table);
    writeCells(()=>['Water','West','8','Horses'].forEach((v,x)=>set(x,5,v)));
  });
  assert.equal(await run(()=>valueAt(6,1)),'43');
  await run(()=>switchTo(1));
  assert.deepEqual(await run(()=>[valueAt(5,0),valueAt(5,1)]),['45','138']);
  await menu('Data','Refresh pivot table');
  assert.deepEqual(await run(()=>[valueAt(0,3),valueAt(5,1),valueAt(5,2)]),['Water','138','8']);
  await menu('Data','Edit pivot table…');
  await p.getByLabel('Filter field',{exact:true}).selectOption('3');await p.getByLabel('Equals').fill('Horses');
  await p.locator('.panel .primary').click();
  assert.deepEqual(await run(()=>{
    change(()=>{
      set(5,3,'=GETPIVOTDATA("Sum of Sales",D2,"Team","Horses","Product","Rope")');
      set(5,4,'=GETPIVOTDATA("Sales",B2,"Team","Cattle")');
      set(5,5,'=GETPIVOTDATA("Sales",B2,"Product","Missing")');
      set(5,6,'=GETPIVOTDATA(B2,"branch[east] product[hay]")');
      set(5,7,'=GETPIVOTDATA(A1,"Sum of Sales")');
      set(5,8,'=GETPIVOTDATA(A1,"Hay West")');
      set(5,9,'=GETPIVOTDATA(A1,"Product[Missing]")');
    });
    loadBook(JSON.parse(serializeBook()));
    return [0,1,3,4,5,6,7,8,9].map(y=>valueAt(5,y));
  }),['45','118','50','#REF!','#REF!','45','118','15','#N/A']);
  await go('D2');await menu('Data','Pivot fields…');
  assert.equal(await p.locator('.pivot-focus b').textContent(),'50');
  assert.match(await p.locator('.pivot-focus code').textContent(),/GETPIVOTDATA.*"Rope"/);
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-pivot.png'});
  await p.locator('.pivot-fields .primary').click();
  assert.deepEqual(await run(()=>[current().name,values[1],current().tables[0].range]),['Details',['Rope','East','50','Horses'],[0,0,3,1]]);
  await press('Control+z');assert.equal(await run(()=>book.index),1);
  await p.locator('#cell-D5').dblclick();
  assert.deepEqual(await run(()=>[current().name,values.length,current().tables[0].range]),['Details',5,[0,0,3,4]]);
});
