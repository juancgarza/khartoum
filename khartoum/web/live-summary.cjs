const {unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Native live summaries and Excel formula interchange',async({p,run,go,menu,click,press,assert,exportFile})=>{
  const orders=[['Barn','Item','Units','Price','Amount'],
    ['East','Shoes','3','22'],['West','Feed','2','12.5'],['East','Hay','4','14.5']];
  await run(rows=>{
    loadBook({name:'Season',index:0,sheets:[sheet('Orders log',rows)]});
    const table=createTable([0,0,4,3],'Orders',{totals:true});
    change(()=>fillTableColumn(table,4,'=[@Units]*[@Price]'));
  },orders);
  const field=(name,value)=>p.getByLabel(name,{exact:true}).selectOption(value);
  await go('C3');await menu('Data','Live summary…');
  const panel=p.locator('.summary-panel');
  assert.equal(await panel.getByText('GROUPBY',{exact:true}).count(),1);
  assert.match(await panel.locator('.summary-expression').textContent(),/^=GROUPBY\(Orders\[/);
  assert.deepEqual(await panel.locator('.summary-sample span').allTextContents(),['Barn','Amount','East','124','West','25','Total','149']);
  await field('Group columns by','0');
  assert(await panel.locator('.primary').isDisabled());
  assert.match(await panel.locator('.problem').textContent(),/different/);
  await field('Group columns by','1');
  await field('Summary function','PERCENTOF');
  await field('Percent of','1');
  assert.equal(await panel.locator('.summary-sample').getByText('53.23%',{exact:true}).count(),1);
  await field('Include rows where','0');
  assert.equal(await panel.locator('.summary-sample').getByText('West',{exact:true}).count(),0);
  assert.equal(await run(()=>book.sheets.length),1);
  await field('Include rows where','-1');
  await field('Summary function','SUM');
  await field('Row order','1');
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-summary-create.png'});
  await click('Create sheet');
  const report=()=>run(()=>{
    const [w,h]=model.getCellArrayStructure(book.index,1,1).DynamicAnchor;
    return seq(h).map(y=>seq(w).map(x=>valueAt(x,y)));
  });
  const start=[
    ['','Item','','',''],
    ['','Feed','Hay','Shoes','Total'],
    ['Barn','Amount','Amount','Amount','Amount'],
    ['East','','58','66','124'],['West','25','','','25'],['Total','25','58','66','149']
  ];
  assert.deepEqual(await report(),start);
  assert.equal(await run(()=>[...entries(current())].length),1);
  assert.equal(await run(()=>current().freezeRows),3);
  const formula=await run(()=>raw(0,0));
  assert.match(formula,/^=PIVOTBY\(Orders\[\[#Headers\],\[#Data\],\[Barn\]\]/);
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-summary-result.png'});
  await run(()=>{switchTo(0);const t=current().tables[0];addTableRow(t);
    writeCells(()=>{set(0,4,'North');set(1,4,'Brush');set(2,4,'2');set(3,4,'14')});switchTo(1)});
  assert.deepEqual((await report()).slice(-3),[
    ['North','28','','','','28'],['West','','25','','','25'],['Total','28','25','58','66','177']
  ]);
  await run(()=>{switchTo(0);writeCells(()=>set(4,0,'Value'));switchTo(1)});
  assert.equal(await run(()=>raw(0,0)),formula.replace('[Amount]','[Value]'));
  assert.equal((await report())[2][1],'Value');
  await run(()=>writeCells(()=>{
    set(0,10,'=GROUPBY(Orders[Barn],Orders[Value],HSTACK(SUM,AVERAGE,PERCENTOF),0,0)');
    set(5,10,'=GROUPBY(Orders[Barn],Orders[Value],LAMBDA(x,ROUND(SUM(x),0)),0,0)');
    set(9,10,'=LET(x,60,y,30,x+y)');
    set(10,10,'="_xleta.SUM _xlpm.x SUM"');
  }));
  const xlsx=await exportFile('Excel workbook (.xlsx)');
  const zip=unzipSync(xlsx);
  const part=strFromU8(zip['xl/worksheets/sheet2.xml']);
  assert.match(part,/<f t="array" ref="A1:F7">_xlfn\.PIVOTBY\(.+_xleta\.SUM,3,1,1,1\)<\/f>/);
  assert(part.includes('_xlfn.HSTACK(_xleta.SUM,_xleta.AVERAGE,_xleta.PERCENTOF)'));
  assert(part.includes('_xlfn.LAMBDA(_xlpm.x,ROUND(SUM(_xlpm.x),0))'));
  assert(part.includes('_xlfn.LET(_xlpm.x,60,_xlpm.y,30,_xlpm.x+_xlpm.y)'));
  const before=await report();
  await run(()=>loadBook(fromExcel(excelBytes(),'Reopened')));
  assert.deepEqual(await report(),before);
  assert.deepEqual(await run(()=>[valueAt(6,10),valueAt(9,10),valueAt(10,10)]),['124','90','_xleta.SUM _xlpm.x SUM']);
  await run(rows=>loadBook({name:'Range',index:0,sheets:[sheet("Q1's sales",rows.map(r=>r.slice(0,4)))]}),orders);
  await go('A1:C4');await menu('Data','Live summary…');
  await field('Group columns by','1');
  await field('Include rows where','0');await field('Equals','1');
  await p.setViewportSize({width:390,height:820});
  await p.waitForTimeout(100);
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-summary-mobile.png'});
  assert(await panel.evaluate(d=>d.scrollWidth<=d.clientWidth&&d.getBoundingClientRect().width<=innerWidth));
  await click('Create sheet');
  assert.match(await run(()=>raw(0,0)),/PIVOTBY\('Q1''s sales'!\$A\$1:\$A\$4/);
  assert.deepEqual((await report()).slice(-2),[['West','2','2'],['Total','2','2']]);
  await press('Control+z');assert.equal(await run(()=>book.sheets.length),1);
},{offline:true});
