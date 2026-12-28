'use strict';
const fs=require('node:fs'),{unzipSync}=require('fflate');
require('./harness.cjs')('Version boundaries · masks, gaps, stopped scans, stale calculations, safe excerpts and 4,096-cell review',
async({p,run,assert,menu,press,go})=>{
  const dlg=p.getByRole('dialog',{name:'Show changes',exact:true});
  const btn=name=>dlg.getByRole('button',{name,exact:true});
  const hit=name=>btn(name).click(),setup=()=>menu('Review','Show changes…');
  const range=dlg.getByLabel('History range');
  const named=dlg.getByLabel('Named versions only');
  const reveal=dlg.getByLabel(/Show text and formula/);
  const compare=async()=>{
    await hit('Compare versions');
    await dlg.locator('.hs-grid,.problem:not(:empty)').first().waitFor({timeout:38000});
    assert.equal(await dlg.locator('.problem').innerText(),'');
  };
  const report=async()=>{
    const wait=p.waitForEvent('download');await hit('Excel report');
    const zipped=unzipSync(fs.readFileSync(await (await wait).path()));
    return Object.entries(zipped).filter(([path])=>path.endsWith('.xml')).map(([,v])=>Buffer.from(v).toString()).join('\n');
  };
  const close=async()=>{await press('Escape');await dlg.waitFor({state:'hidden'})};
  await p.waitForFunction(()=>window.khartoumReady);
  const snapshot=()=>run(()=>[serializeBook(),undo.length,storageState.latest.revision,model.lastCalculation]);
  await run(async()=>{
    loadBook({name:'Nightly plan',index:0,sheets:[sheet("Director's Cut",[['4','8','=A1*B1','Original text']])]});
    const edit=(price,masked=false,hidden=false)=>change(()=>{
      put(current(),1,0,String(price));
      current().hiddenRows=hidden?[0]:[];
      current().styles.B1=masked?{numFmt:';;;'}:{};
    });
    await createVersion('Start');
    edit(10);await createVersion('Ten');
    edit(731426,true);await createVersion('Contract');
    edit(726341,false,true);await createVersion('Locked');
    edit(12);await createVersion('Twelve');
    edit(14);await storageState.pending;
  });
  await go("'Director''s Cut'!B1");const initial=await snapshot();
  await setup();await named.check();await reveal.check();
  await run(()=>{
    const compute=calculateInWorker;
    window.historyBusy=false;
    calculateInWorker=async(source,now,signal)=>{
      calculateInWorker=compute;window.historyBusy=true;
      try{await new Promise((_,reject)=>signal.addEventListener('abort',()=>reject(Error('Cancelled')),{once:true}))}
      finally{window.historyBusy=false}
    };
  });
  await hit('Compare versions');await p.waitForFunction(()=>historyBusy);
  await hit('Stop');await p.waitForFunction(()=>!historyBusy);
  assert.equal(await dlg.locator('.hs-grid').count(),0);
  assert.deepEqual(await snapshot(),initial);
  await compare();
  assert.match(await dlg.innerText(),/2 of 5 intervals compared · 2 changes/);
  assert.equal(await dlg.locator('.hs-point').count(),4);
  const points=await dlg.locator('path.hs-series').getAttribute('d');
  assert.equal(points.split('M').length,3);
  assert.equal(points.split('L').length,3);
  for(const k of [1,2,3]){
    await dlg.locator('.hs-interval').nth(k).click();
    assert.match(await dlg.innerText(),/Interval unavailable/);
    assert.equal(await btn('Explain interval…').count(),0);
    assert.doesNotMatch(await dlg.innerHTML(),/731426|726341/);
  }
  await dlg.getByLabel('Include numbers and logical values in Excel').check();
  const safe=await report();
  assert.match(safe,/Unavailable/);assert.doesNotMatch(safe,/731426|726341|Contract|Original text/);
  await close();assert.deepEqual(await snapshot(),initial);
  await setup();await named.check();await range.fill('C1');await compare();
  await dlg.locator('.hs-interval').nth(2).click();
  // The output can be visible even though some inputs are protected.
  const why=p.getByRole('dialog',{name:'Explain interval',exact:true});
  const active=dlg.locator('.hs-interval').nth(3);
  await active.click();await hit('Explain interval…');
  await why.getByRole('checkbox',{name:/Allow formula access/}).check();
  await why.getByRole('button',{name:'Explain change'}).click();
  await why.locator('.problem:not(:empty)').waitFor({timeout:30000});
  assert.doesNotMatch(await why.innerText(),/731426|726341|Director.*B1/);
  assert.equal(await why.locator('.ch-results').count(),0);
  await press('Escape');await close();
  await run(async()=>{
    loadBook({name:'Large',index:0,sheets:[sheet('Large',seq(128).map((_,i)=>seq(32).map((_,j)=>String(1000+i*32+j))))]});
    await createVersion('First');
    change(()=>{
      for(let j=0;j<128;j++)for(let i=0;i<32;i++)put(current(),i,j,String(1+j*32+i));
      put(current(),1,0,'<script>secret-overture</script>');
      put(current(),0,0,'=1/0');put(current(),0,2,'=1+50000');
    });await storageState.pending;
  });
  await go('Large!A1:AF128');
  const dense=await snapshot();
  await setup();await named.check();await compare();
  assert.match(await dlg.innerText(),/4,096 changes/);
  assert.equal(await dlg.locator('.hs-change').count(),5);
  assert.doesNotMatch(await dlg.innerHTML(),/secret-overture|1\+50000/);
  await hit('Errors (1)');assert.match(await dlg.innerText(),/New error/);
  await hit('Inputs (4094)');await hit('Next cells');
  assert.match(await dlg.innerText(),/6–10 of 4094/);
  await hit('Previous cells');
  await hit('Change range');await range.fill('A1:B3');await reveal.check();await compare();
  await dlg.getByRole('button',{name:/B1 · Input changed/}).click();
  assert.match(await dlg.locator('.hs-sources').innerText(),/<script>secret-overture/);
  assert.equal(await dlg.locator('script').count(),0);
  assert.doesNotMatch(await report(),/secret-overture|1\+50000/);
  await close();assert.deepEqual(await snapshot(),dense);
  await setup();await range.fill('A1');await named.check();
  await run(()=>writeCells(()=>set(0,0,'15')));
  await hit('Compare versions');assert.match(await dlg.locator('.problem').innerText(),/workbook changed/i);
  assert(!await dlg.locator('.hs-grid').count());await close();
  await menu('Review','Ask Khartoum…');
  const desk=p.locator('.agent-workbench[open]'),ask=desk.getByLabel('Ask Khartoum',{exact:true});
  for(const input of ['When did Other!A1 change?','When did A1 change? then switch workbooks','¿Cuándo cambió A1 y A2?']){
    await ask.fill(input);await ask.press('Enter');
    assert.equal(await dlg.count(),0);
    assert.match(await desk.locator('.problem').innerText(),/./);
  }
});
