'use strict';
require('./harness.cjs')('Guided examples open built-in workbooks offline and Undo returns to the original',
async({p,run,assert,press,click})=>{
  await p.waitForFunction(()=>window.khartoumReady);
  const original=await run(()=>serializeBook());
  const menu=p.locator('.walkthroughs[open]');
  const desk=p.locator('.agent-workbench[open]');
  const open=async id=>{
    await p.click('#file');await click('Guided examples…');await menu.waitFor();
    assert.equal(await menu.locator('a').count(),0);
    assert.equal(await menu.locator('button.guide-option').count(),13);
    await menu.locator('[data-guide="'+id+'"]').click();await desk.waitFor();
  };
  const back=async()=>{
    await press('Escape');await desk.waitFor({state:'hidden'});
    await p.click('#undo');assert.equal(await run(()=>serializeBook()),original);
  };
  await open('investigate');
  assert.equal(await run(()=>book.name),'Intermission');
  await desk.getByRole('button',{name:'Allow formula access and investigate'}).waitFor();
  assert.equal(await desk.locator('.iv-step').count(),0);await back();
  await open('sources');assert.equal(await run(()=>book.name),'Marquee');
  assert(await run(()=>workbookSnapshots.has(book)));
  await back();
  await open('changes');assert.equal(await p.inputValue('#address'),'E22');await back();
},{offline:true});
