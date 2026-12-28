'use strict';
const test=require('./harness.cjs'),fs=require('node:fs');
test('Nested SUBTOTALs, outlines and cross-sheet row changes',async({p,run,go,press,assert,menu,click})=>{
  await p.waitForFunction(()=>window.khartoumReady);
  await run(()=>{
    const s=sheet('Orders',[['District','Category','Amount','Fee'],
      ['East','Feed','10','1'],['East','Feed','15','2'],['East','Tack','5','3'],
      ['West','Feed','12','4'],['West','Tack','10','5'],['West','Tack','25','6'],[],['Footer']]);
    s.styles.C2={numFmt:'$0.00'};s.notes={A9:'Below the list'};
    s.page={areas:[[0,0,3,8]],rows:[0,0]};s.widths={0:200,1:150,2:130,3:100};
    loadBook({name:'Districts',sheets:[s,sheet('Check',[['=Orders!A9','=Orders!C7','=SUBTOTAL(9,Orders!C2:C7)']])],index:0});
  });
  const other=()=>run(()=>seq(3).map(x=>model.getCell(1,1,x+1).text));
  const expect=async()=>{
    assert.deepEqual(await run(()=>[3,5,6,8,11,12,13].map(y=>[valueAt(2,y),valueAt(3,y)])),
      [['25','3'],['5','3'],['30','6'],['12','4'],['35','11'],['47','15'],['77','21']]);
    assert.deepEqual(await other(),['Footer','25','77']);
    assert.deepEqual(await run(()=>[current().notes.A16,current().page.areas,current().page.rowBreaks,raw(2,13)]),
      ['Below the list',[[0,0,3,15]],[7],'=SUBTOTAL(9,C2:C13)']);
  };
  await go('A1:D7');await menu('Data','Subtotal…');
  const dialog=p.getByRole('dialog',{name:'Subtotal',exact:true});
  await dialog.getByRole('button',{name:'Then by'}).click();
  await dialog.getByLabel('C · Amount').check();await dialog.getByLabel('Page break between groups').check();
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-subtotal-editor.png'});
  await click('Insert subtotals');await dialog.waitFor({state:'detached'});
  await expect();
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-subtotal.png'});
  await press('Control+z');assert.equal(await run(()=>raw(0,8)),'Footer');
  await press('Control+y');await expect();
  await p.getByRole('button',{name:'Show rows level 2',exact:true}).click();
  assert.deepEqual(await run(()=>seq(14).filter(y=>!gridState.y.hidden(y))),[0,6,12,13]);
  assert.equal(await run(()=>valueAt(2,13)),'77');
  await p.getByRole('button',{name:'Show rows level 4',exact:true}).click();
  const bytes=await run(()=>toBase64(excelBytes()));
  if(process.env.SUBTOTAL_XLSX)fs.writeFileSync(process.env.SUBTOTAL_XLSX,Buffer.from(bytes,'base64'));
  await run(v=>loadBook(fromExcel(fromBase64(v),'Reopened')),bytes);
  await expect();
  await go('A1:D14');await menu('Data','Subtotal…');await click('Remove rows');
  await p.getByRole('dialog',{name:'Remove subtotals'}).waitFor({state:'detached'});
  assert.deepEqual(await other(),['Footer','25','77']);
  assert.deepEqual(await run(()=>[raw(0,8),current().notes.A9,current().page.areas,current().outline?.rows,book.sheets[1].rows[0][1]]),
    ['Footer','Below the list',[[0,0,3,8]],undefined,'=Orders!C7']);
  await run(()=>insertSubtotals([0,0,3,6],{fields:[0],columns:[2],operation:1,above:true}));
  assert.deepEqual(await run(()=>[raw(0,1),raw(0,2),raw(0,6),raw(2,1),valueAt(2,2)]),
    ['Grand Average','East Average','West Average','=SUBTOTAL(1,C3:C10)','10']);
  await run(()=>writeCells(()=>set(2,3,'40')));
  assert.equal(await run(()=>valueAt(2,2)),'20');
  const error=await run(()=>{
    writeCells(()=>set(9,1,'Other column'));
    try{removeSubtotals([0,0,3,9],[1,2,6])}catch(e){return e.message}
  });
  assert.match(error,/other data/);
  assert.equal(await run(()=>raw(9,1)),'Other column');
});
