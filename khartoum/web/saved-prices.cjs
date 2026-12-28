'use strict';
const fs=require('node:fs'),path=require('node:path');
require('./harness.cjs')('Saved prices from Excel spill offline, remain removable and yield to a local source',
async({p,assert,run,menu,press,openFile,exportFile})=>{
  const source='=STOCKHISTORY("TROT",45000,45001,0,0)',other='=STOCKHISTORY("PACE",45000,45001,0,1,1)';
  await run(({source,other})=>{
    const quotes=sheet('Quotes',[[source,'',other,'=SUM(B1:B2)','','=SUM(C2:C3)'],
      [],[],['Symbol','Date','Close'],['TROT','45000','2'],['TROT','45001','3']]);
    const savedPrices=[{source,width:2,data:[45000,5,45001,7]},{source:other,width:1,data:[3,4]}];
    loadBook({name:'Prices',index:0,sheets:[quotes],savedPrices});
  },{source,other});
  const state=()=>run(()=>[valueAt(1,0),valueAt(1,1),valueAt(3,0),valueAt(5,0),book.savedPrices?.length]);
  const saved=['5','7','12','7',2];
  assert.deepEqual(await state(),saved);
  const file=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(path.join(process.env.AUDIT_OUT,'Prices.xlsx'),file);
  await openFile('Reopen prices.xlsx',file);
  await p.waitForFunction(()=>book.name==='Reopen prices');
  assert.deepEqual(await state(),saved);
  assert.deepEqual(await run(()=>book.savedPrices.map(row=>row.source)),[source,other]);
  const copies=await run(async()=>Promise.all([false,true].map(async responses=>{
    const copy=openPortableFile(await portableFile({responses}).text());
    return copy.savedPrices?.length||0;
  })));
  assert.deepEqual(copies,[0,2]);
  const checks=await run(source=>{
    const valid=book.savedPrices[0],reject=[];
    for(const record of [{...valid,source:source.replace('45001','C2')},{...valid,data:[1]},
      {...valid,source:'=TODAY()'},{...valid,data:[1,'2']},{...valid,width:1}]){
      try{checkPrices({savedPrices:[record]});reject.push(false)}catch{reject.push(true)}
    }
    const conflicts={used:0,saved:new Map(),conflicts:new Set()};
    readPrices(current(),conflicts,[{source,area:[0,0,1,1],first:'45000'}]);
    const test={rows:[[source,'3'],['45001','4']]};
    readPrices(test,conflicts,[{source,area:[0,0,1,1],first:'45000'}]);
    readPrices(test,conflicts,[{source,area:[0,0,1,1],first:'45001'}]);
    return [...reject,conflicts.conflicts.has(source),!conflicts.saved.size];
  },source);
  assert.ok(checks.every(Boolean));
  for(const change of [source.replace('45001','45002'),source.replace('TROT','PACE'),source.replace('45000','B5')]){
    await run(formula=>writeCells(()=>set(0,0,formula)),change);
    assert.equal(await run(()=>valueAt(0,0)),'#BLOCKED!');
    await press('Control+z');assert.deepEqual(await state(),saved);
  }
  await run(()=>saveFeedBindings(['A4:C6','','']));
  assert.equal(await run(()=>valueAt(3,0)),'5');
  await press('Control+z');assert.deepEqual(await state(),saved);
  await menu('Data','Connected formulas…');
  const panel=p.locator('.service-dialog');
  await panel.getByText('2 saved price requests from Excel').click();
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-price-saved.png'});
  await panel.getByRole('button',{name:'Forget saved prices'}).click();
  await panel.getByRole('button',{name:'Done'}).click();
  assert.equal(await run(()=>valueAt(0,0)),'#BLOCKED!');
  await press('Control+z');assert.deepEqual(await state(),saved);
});
