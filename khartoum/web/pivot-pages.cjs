'use strict';
const test=require('./harness.cjs'),fs=require('node:fs');
test('Pivot report filters, page generation and one-step undo',async({p,run,menu,go,press,assert,click})=>{
  await p.waitForFunction(()=>window.khartoumReady);
  const roundTrip=async file=>{
    const r=await run(()=>{
      const bytes=excelBytes(),next=fromExcel(bytes,'Clinic');
      loadBook(next);
      return {bytes:toBase64(bytes),warnings:book.importWarnings||[],
        captions:book.sheets.slice(1).map(s=>s.pivotViews?.[0]?.pages.map(p=>p.value))};
    });
    assert.deepEqual(r.warnings,[]);
    if(process.env.PIVOT_PAGES)fs.writeFileSync(process.env.PIVOT_PAGES+'/'+file+'.xlsx',Buffer.from(r.bytes,'base64'));
    return r.captions;
  };
  await run(()=>loadBook({name:'Clinic',index:0,sheets:[sheet('Sources',[
    ['District'],['Oak'],['Lime'],['Pine'],['Pine'],['Maple'],['Fir'],['Juniper']])]}));
  await go('A1:A8');await menu('Data','Pivot table…');
  const ui=p.getByRole('dialog',{name:'Pivot report filters'});
  await ui.getByRole('button',{name:'Create'}).click();
  assert.equal(await run(()=>valueAt(1,0)),'(All)');
  await go('B1');await menu('Data','Show report filter pages…');
  const dialog=p.getByRole('dialog',{name:'Show report filter pages'});
  assert.match(await dialog.innerText(),/6 new sheets/);
  await click('Create sheets');
  const names=['Oak','Lime','Pine','Maple','Fir','Juniper'];
  assert.deepEqual(await run(()=>book.sheets.slice(2).map(s=>s.name)),names);
  assert.equal(await run(()=>new Set(model.pivots.flat().map(v=>v.name)).size),7);
  await press('Control+z');assert.equal(await run(()=>book.sheets.length),2);
  await press('Control+y');assert.equal(await run(()=>book.sheets.length),8);
  assert.deepEqual(await roundTrip('filter-only'),[[],...names.map(n=>[n])]);
  await run(()=>switchTo(2));await go('B1');await menu('Data','Edit pivot table…');
  await ui.getByLabel('Report filter District').selectOption({label:'Pine'});
  assert.match(await ui.innerText(),/2 matching source rows/);
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-pivot-pages.png'});
  await ui.getByRole('button',{name:'Apply'}).click();
  assert.equal(await run(()=>valueAt(1,0)),'Pine');
  await menu('Data','Show details');
  assert.deepEqual(await run(()=>current().rows),[['District'],['Pine'],['Pine']]);
  await run(()=>{
    const s=sheet('Visits',[['Branch','Category','Units'],['East','Tack','5'],['East','Fees','6'],
      ['West','Tack','9'],['West','Fees','2'],['West','Tack','7']]);
    loadBook({name:'Sales',index:0,sheets:[s]});
    putPivot(buildPivotLayout({name:'ByBranch',source:{sheet:s.name,range:[0,0,2,5]},totals:true,subtotals:false,
      pages:[{field:'Branch',value:'East'}],rowFields:['Category'],colFields:[],values:[pivotValue('Units','SUM')]}));
  });
  await go('B2');await menu('Data','Show report filter pages…');await click('Create sheets');
  const report=()=>run(()=>book.sheets.slice(2).map((s,j)=>[s.name,s.rows[0][1],model.getCell(j+2,6,2).text]));
  assert.deepEqual(await report(),[['East','East','11'],['West','West','18']]);
  assert.deepEqual(await roundTrip('reports'),[['East'],['East'],['West']]);
  assert.deepEqual(await report(),[['East','East','11'],['West','West','18']]);
  await run(()=>{switchTo(0);writeCells(()=>set(2,3,'19'))});
  assert.equal((await report())[1][2],'28');
});
