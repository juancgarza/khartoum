'use strict';
const fs=require('node:fs'),os=require('node:os'),path=require('node:path');
const {pathToFileURL}=require('node:url'),guideFile=require('./guide-file.cjs');
require('./harness.cjs')('Portable range review · six live results, selected total, filtered list, explanation and no automatic browser grants',
async({p,run,assert,press,file})=>{
  const folder=fs.mkdtempSync(path.join(os.tmpdir(),'kh-range-'));
  try{
    const requests=[];p.on('request',r=>{if(/^https?:/i.test(r.url()))requests.push(r.url())});
    await p.context().setOffline(true);
    const guide=guideFile(file,folder,'range');
    const desk=p.locator('.agent-workbench[open]'),btn=name=>desk.getByRole('button',{name,exact:true});
    const click=name=>btn(name).click({timeout:6000});
    await p.goto(pathToFileURL(guide).href);
    await btn('Explain E5').waitFor({timeout:30000});
    const before=await run(()=>[serializeBook(),undo.length]);
    assert.equal(await desk.locator('.wm-row').count(),6);assert.equal(await desk.locator('.wm-tile').count(),6);
    assert.equal(await desk.locator('.wm-row[aria-pressed=true] code').innerText(),'E5');
    assert(!await desk.getByRole('checkbox',{name:/Include numbers/}).isChecked());
    for(const width of [360,390,768,1220]){
      await p.setViewportSize({width,height:820});
      const fit=await desk.evaluate(el=>[el,...el.querySelectorAll('form,.aw-view,.wm-map,.wm-work,.wm-foot')]
        .map(n=>n.scrollWidth-n.clientWidth));
      assert.ok(Math.max(...fit)<=1,JSON.stringify({width,fit}));
      if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:path.join(process.env.AUDIT_OUT,'map-'+width+'.png')});
      await click('Results (6)');await click('All (6)');
      await desk.locator('.wm-list').getByRole('button',{name:/!E5 · Result changed/}).click();
    }
    await click('Explain E5');
    const permit=desk.getByRole('checkbox',{name:/Allow formula access/});
    assert(!await permit.isChecked());await permit.check();await click('Explain change');
    await btn('Ticket price').waitFor({timeout:30000});
    assert.equal(await desk.locator('.ch-lead strong').innerText(),'−$120.00');
    await click('Back to range');
    await click('Explain E5');assert(!await permit.isChecked());
    await click('Back to range');await click('Add to recipe');
    assert(!await desk.getByRole('checkbox',{name:/Allow formula comparisons/}).isChecked());
    await press('Escape');
    assert.deepEqual(await run(()=>[serializeBook(),undo.length]),before);
    await run(()=>storageState.pending);await p.reload();await p.waitForFunction(()=>window.khartoumReady);
    assert.equal(await desk.count(),0);
    assert.deepEqual(requests,[]);
  }finally{fs.rmSync(folder,{recursive:true,force:true})}
});
