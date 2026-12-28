'use strict';
const fs=require('node:fs');
require('./harness.cjs')('Series, trend, drag patterns, calendar units and fill direction',
async({p,assert,run,go,press,menu,exportFile,openFile})=>{
  await run(()=>{
    const s=sheet('Calendar',[
      ['Number','Growth','Weekday','Monthly','Date','Trend','Curve','Parts','Quarter','Month','Formula'],
      ['1','2','2026-12-25','2024-01-31','2024-02-29','3','3','INV-009','Q3','September','=A2*2'],
      ['','','','','','5','6'],
      ['','','','','','8','12']
    ]);
    s.widths={0:112,1:114,2:135,3:138,4:136,5:124,6:136,7:114,8:94,9:109};
    for(let x=0;x<11;x++)s.styles[ref(x,0)]={bold:true};
    loadBook({name:'Schedule',index:0,sheets:[s]});
  });
  const dlg=p.locator('.series-dialog'),field=name=>dlg.getByLabel(name,{exact:true}),fill=dlg.locator('button.primary');
  const show=async range=>{await go(range);await menu('Edit','Series…')};
  const read=(x,y,n)=>run(({x,y,n})=>seq(n).map(i=>raw(x,y+i)),{x,y,n});
  const dates=async(x,n)=>run(({x,n})=>seq(n).map(i=>renderedValue(valueAt(x,i+1),numberAt(x,i+1),styleAt(x,i+1))),{x,n});
  await show('A2');await field('Step value').fill('1.5');await field('Stop value').fill('8');
  await p.waitForFunction(()=>document.querySelector('.series-status')?.textContent.includes('A2:A6'));
  await fill.click();
  assert.deepEqual(await read(0,1,6),['1','2.5','4','5.5','7','']);
  await press('Control+z');assert.deepEqual(await read(0,1,3),['1','','']);
  await show('B2:B6');await field('Series type').selectOption('growth');await fill.click();
  assert.deepEqual(await read(1,1,5),['2','4','8','16','32']);
  await show('C2:C8');assert.equal(await field('Series type').inputValue(),'date');
  await field('Date unit').selectOption('weekday');
  await p.waitForFunction(()=>document.querySelector('.series-preview')?.textContent.includes('2027-01-04'));
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-series.png'});
  await p.setViewportSize({width:375,height:812});
  assert.ok(await dlg.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-series-mobile.png'});
  await p.setViewportSize({width:1320,height:884});
  await fill.click();
  assert.deepEqual((await dates(2,7)).slice(1),['2026-12-28','2026-12-29','2026-12-30','2026-12-31','2027-01-01','2027-01-04']);
  await show('D2:D10');await field('Date unit').selectOption('month');
  await field('Stop value').fill('2024-04-30');await fill.click();
  assert.deepEqual((await dates(3,4)).slice(1),['2024-02-29','2024-03-31','2024-04-30']);
  assert.deepEqual(await read(3,5,2),['','']);
  await show('E2:E6');await field('Date unit').selectOption('year');await fill.click();
  assert.deepEqual((await dates(4,5)).slice(1),['2025-02-28','2026-02-28','2027-02-28','2028-02-29']);
  await show('F2:F7');await field('Trend').check();await fill.click();
  const trend=(await read(5,1,6)).map(Number);
  assert.deepEqual(trend.slice(0,3),[3,5,8]);
  assert.ok(Math.abs(trend[3]-31/3)<1e-12);
  await show('G2:G7');await field('Series type').selectOption('growth');await field('Trend').check();await fill.click();
  assert.deepEqual(await read(6,1,6),['3','6','12','24','48','96']);
  await show('H2:J6');await field('Series type').selectOption('auto');await fill.click();
  assert.deepEqual(await read(7,1,5),['INV-009','INV-010','INV-011','INV-012','INV-013']);
  assert.deepEqual(await read(8,1,5),['Q3','Q4','Q1','Q2','Q3']);
  assert.deepEqual(await read(9,1,5),['September','October','November','December','January']);
  const drag=(source,dest,control=false)=>run(({source,dest,control})=>fillRange(rangeOf(source),rangeOf(dest),true,control),{source,dest,control});
  await drag('K2','K2:K5');assert.deepEqual(await read(10,1,4),['=A2*2','=A3*2','=A4*2','=A5*2']);
  await drag('A2','A2:A7',true);assert.deepEqual(await read(0,1,6),['1','2','3','4','5','6']);
  await drag('D2:D3','D2:D8');assert.equal((await dates(3,7)).at(-1),'2024-07-31');
  await run(()=>writeCells(()=>{set(12,4,'Friday');set(13,4,'12');set(14,4,'=B5*3')}));
  await drag('M5','M2:M6');
  assert.deepEqual(await read(12,1,5),['Tuesday','Wednesday','Thursday','Friday','Saturday']);
  await go('N2:N5');await menu('Edit','Fill up');assert.deepEqual(await read(13,1,4),['12','12','12','12']);
  await go('N5:O5');await menu('Edit','Fill left');assert.deepEqual(await read(13,4,1),['=A5*3']);
  await run(()=>writeCells(()=>set(0,9,'0.1')));
  await show('A10:E10');assert.equal(await field('Series in').inputValue(),'rows');
  await field('Step value').fill('0.1');await fill.click();
  assert.deepEqual(await run(()=>seq(5).map(i=>raw(i,9))),['0.1','0.2','0.3','0.4','0.5']);
  await show('A2');await field('Stop value').fill('-1');await fill.click();
  assert.match(await dlg.locator('.problem').textContent(),/direction/);await press('Escape');
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Series.xlsx',bytes);
  await openFile('Schedule again.xlsx',bytes);await p.waitForFunction(()=>book.name==='Schedule again');
  assert.equal((await dates(3,7)).at(-1),'2024-07-31');
  assert.equal(await run(()=>valueAt(10,4)),'8');
  await run(()=>{current().protection={sheet:true};current().styles.E3={...current().styles.E3,locked:false}});
  await assert.rejects(drag('E2','E2:E5'),/locked/);
  assert.equal((await dates(4,2))[1],'2025-02-28');
});
