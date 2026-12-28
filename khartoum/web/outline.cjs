'use strict';
const test=require('./harness.cjs');
const fs=require('node:fs');
test('Excel outlines, keyboard grouping and visible totals',async({p,run,go,press,assert,menu,click})=>{
  await p.waitForFunction(()=>window.khartoumReady);
  await run(()=>{
    const s=sheet('Visits',[['Team','Units','Rate','Fee','Amount','Visible','Everything'],
      ...seq(12).map(i=>['Crew '+(i+1),String(i+1),'5','2','=B'+(i+2)+'*C'+(i+2)+'+D'+(i+2)]),
      ['Total','=SUM(B2:B13)','','','=SUM(E2:E13)','=SUBTOTAL(109,B2:B13)','=SUBTOTAL(9,B2:B13)']]);
    s.widths={0:155,1:105,2:85,3:90,4:116,5:119,6:140};
    s.freezeRows=1;s.freezeCols=1;s.hiddenRows=[3];
    loadBook({name:'Summary',sheets:[s],index:0});
  });
  const button=name=>p.getByRole('button',{name,exact:true});
  const visible=()=>run(()=>[valueAt(5,13),valueAt(6,13),Array.from(new Set(hiddenGridRows(current(),0))).sort((a,b)=>a-b)]);
  await go('B2:B13');await press('Alt+Shift+ArrowRight');
  await button('Group').click();await go('B3:B5');await menu('Data','Group…');await click('Group');
  await go('C1:D1');await menu('Data','Group…');await click('Group');
  await button('Collapse rows 3–5').click();
  assert.deepEqual(await visible(),['69','78',[2,3,4]]);
  await button('Collapse columns C–D').click();
  assert.deepEqual(await run(()=>[gridState.x.hidden(2),gridState.x.hidden(3),gridState.y.hidden(4)]),[true,true,true]);
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-outline.png'});
  const bytes=await run(()=>toBase64(excelBytes()));
  if(process.env.OUTLINE_XLSX)fs.writeFileSync(process.env.OUTLINE_XLSX,Buffer.from(bytes,'base64'));
  await run(v=>loadBook(fromExcel(fromBase64(v),'Test')),bytes);
  assert.deepEqual(await visible(),['69','78',[2,3,4]]);
  await button('Show rows level 1').click();
  assert.deepEqual((await visible()).slice(0,2),['0','78']);
  await button('Show rows level 2').click();assert.deepEqual(await visible(),['69','78',[2,3,4]]);
  await button('Expand columns C–D').click();assert(!await run(()=>gridState.x.hidden(2)));
  await button('Expand rows 3–5').click();assert.deepEqual(await visible(),['78','78',[]]);
  // A manual hide inside a collapsed range has one shared flag in XLSX.
  // Within a Khartoum session a separate manual hide always survives.
  await run(()=>change(()=>current().hiddenRows=[3]));
  await button('Collapse rows 2–13').click();await button('Expand rows 2–13').click();
  assert.deepEqual(await visible(),['75','78',[3]]);
  await press('Control+8');assert.equal(await p.locator('.outline-rail').count(),0);
  await press('Control+8');assert(await p.locator('.outline-rail').count());
  await go('B1');await run(()=>shiftGrid('row',false,2));
  assert(await button('Collapse rows 4–15').isVisible());
  await press('Control+z');await go('B3:B5');await menu('Data','Ungroup…');await click('Ungroup');
  assert.equal(await run(()=>current().outline.rows.length),1);
  await menu('Data','Outline settings…');
  await p.getByLabel('Summary columns to the right').uncheck();await click('Apply');
  assert.equal(await button('Collapse columns C–D').evaluate(el=>el.closest('th').dataset.x),'1');
  await p.setViewportSize({width:390,height:824});await button('Collapse rows 2–13').click();
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-outline-phone.png'});
  await button('Show rows level 2').click();assert.deepEqual(await visible(),['75','78',[3]]);
  const result=await run(()=>{
    const s=sheet('Nesting');
    for(let i=0;i<7;i++)groupDelta(s,'y',i,100-i,1);
    try{groupDelta(s,'y',12,18,1);return false}catch(e){return /eight/.test(e.message)}
  });
  assert(result);
});
