'use strict';
const fs=require('node:fs');
require('./harness.cjs')('Spill outlines, blocked cells, merged ranges, compressed sequences, undo and Excel exchange',
async({p,run,assert,press,go,menu,openFile,exportFile})=>{
  const requests=[];
  p.on('request',r=>{if(/^https?:/i.test(r.url()))requests.push(r.url())});
  const win=p.locator('.spill-window'),button=name=>win.getByRole('button',{name,exact:true});
  const click=name=>button(name).click({timeout:4000});
  const close=()=>click('Close Inspect spill');
  const inspect=()=>menu('Audit','Inspect spill…');
  const snap=async tag=>{
    assert(await win.evaluate(el=>el.scrollWidth<=el.clientWidth+1&&el.querySelector('.tool-body').scrollWidth<=el.clientWidth+1));
    if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:process.env.AUDIT_OUT+'/spill-'+tag+'.png'});
  };
  const blocked=p.locator('#grid td i.spill-edge.is-blocked'),normal=p.locator('#grid td i.spill-edge:not(.is-blocked)');
  const load=async()=>{
    await run(()=>{
      const plan=sheet('List',[['=SEQUENCE(6,3,21)','','','','=SUM(A1#)'],['','Existing note'],['','','=""']]);
      plan.merges=[[1,4,3,4]];
      const calc=sheet('Scale',[['=SUM(SEQUENCE(1000,1000))','=SEQUENCE(1000,1001)','', '=SEQUENCE(10000,10000)'],
        ['=INDEX(SEQUENCE(1000,1000),900,99)'],['=VAR.P(SEQUENCE(1024,512))'],['=SUMPRODUCT(SEQUENCE(250000,2))']]);
      loadBook({name:'Room',index:0,sheets:[plan,calc]});
    });
    await go('List!A1');
  };
  await load();
  const before=await run(()=>serializeBook());
  assert.equal(await run(()=>valueAt(0,0)),'#SPILL!');
  assert(await blocked.count()>=12);await inspect();
  assert.match(await win.innerText(),/3 obstructions/);assert.equal(await win.locator('.spill-map i').count(),18);
  assert.match(await win.innerText(),/B5:D5/);assert(!/Existing note/.test(await win.innerText()));
  await snap('desktop');await p.setViewportSize({width:360,height:754});await snap('phone');
  await p.setViewportSize({width:1320,height:884});
  await click('Go to B5:D5 · Merged cells');assert.equal(await p.inputValue('#address'),'B5');
  await click('Select occupied cells');assert.equal(await p.inputValue('#address'),'B2,C3');
  assert(await blocked.count()>0);assert.equal(await run(()=>serializeBook()),before);
  await click('Select range');assert.equal(await p.inputValue('#address'),'A1:C6');
  await click('Go to formula');await close();
  await menu('Audit','Error checking…');
  const errors=p.locator('.error-window');
  await errors.getByRole('button',{name:'Inspect spill…',exact:true}).click();
  await click('Select occupied cells');await press('Delete');
  assert.equal(await run(()=>valueAt(0,0)),'#SPILL!');assert.match(await win.innerText(),/1 obstruction\b/);
  await click('Go to B5:D5 · Merged cells');await p.click('#merge');
  assert.match(await win.innerText(),/Dynamic array/);
  assert.deepEqual(await run(()=>[valueAt(0,0),valueAt(2,5),valueAt(4,0)]),['21','38','531']);
  assert(await normal.count()>=12);await close();await go('C6');await inspect();
  assert.match(await win.innerText(),/List!A1/);await click('Select range');
  assert.equal(await p.inputValue('#address'),'A1:C6');await close();
  await press('Control+z');assert.equal(await run(()=>valueAt(0,0)),'#SPILL!');
  await press('Control+z');assert.equal(await run(()=>serializeBook()),before);
  await go('Scale!A1');
  const scale=()=>run(()=>[valueAt(0,0),valueAt(0,1),valueAt(0,3),valueAt(1,0),valueAt(3,0),model.results[1].cells.size]);
  assert.deepEqual(await scale(),['500000500000','899099','125000250000','#SPILL!','#SPILL!',6]);
  await go('B1');await inspect();assert.match(await win.innerText(),/250,000-cell/);await snap('capacity');await close();
  await go('List!A1');
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Room.xlsx',bytes);
  await openFile('Reopened.xlsx',bytes);await p.waitForFunction(()=>book.name==='Reopened');
  await go('List!A1');await inspect();
  assert.match(await win.innerText(),/3 obstructions/);
  await close();await go('Scale!A1');assert.deepEqual(await scale(),['500000500000','899099','125000250000','#SPILL!','#SPILL!',6]);
  // A hidden range may not be exposed by selecting the anchor.
  await run(()=>loadBook({name:'Limited',index:0,sheets:[{...sheet('Plan',[['=SEQUENCE(3,2)'],['','HIDDEN']]),hiddenRows:[1]}]}));
  await go('A1');await inspect();assert.match(await win.innerText(),/unavailable/);
  assert.doesNotMatch(await win.innerText(),/B2|HIDDEN|A1:B3/);assert.equal(await blocked.count(),0);await close();
  assert.deepEqual(requests,[]);
},{offline:true});
