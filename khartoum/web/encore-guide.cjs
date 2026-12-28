'use strict';
const fs=require('node:fs'),os=require('node:os'),path=require('node:path');
const {pathToFileURL}=require('node:url'),guideFile=require('./guide-file.cjs');
require('./harness.cjs')('Portable Encore · desktop, mobile, offline replay, undo and Spanish Ask',
async({p,run,assert,press,menu,file,go})=>{
  const folder=fs.mkdtempSync(path.join(os.tmpdir(),'kh-encore-'));
  try{
    const traffic=[];p.on('request',r=>{if(/^https?:/i.test(r.url()))traffic.push(r.url())});
    await p.context().setOffline(true);
    const guide=guideFile(file,folder,'encore');
    const desk=p.locator('.agent-workbench[open]'),button=name=>desk.getByRole('button',{name,exact:true});
    const click=name=>button(name).click({timeout:6000});
    await p.goto(pathToFileURL(guide).href);
    await button('Ticket price').waitFor({timeout:30000});
    const initial=await run(()=>serializeBook());
    assert.equal(await desk.locator('.ch-heading h3').textContent(),'Theater share');
    assert.equal(await desk.locator('.ch-lead strong').textContent(),'−$120.00');
    assert.doesNotMatch(await desk.locator('.ch-scale').innerText(),/differ by/);
    for(const width of [360,390,768,1200]){
      await p.setViewportSize({width,height:820});
      const fit=await desk.evaluate(el=>[el,el.querySelector('.aw-view'),el.querySelector('.ch-rows'),el.querySelector('.ch-detail'),
        el.querySelector('form')].map(n=>n.scrollWidth-n.clientWidth));
      if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:path.join(process.env.AUDIT_OUT,'encore-'+width+'.png')});
      assert.ok(Math.max(...fit)<=1,JSON.stringify({width,fit}));
      await click('All combinations (8)');await click('Contributions');
    }
    await click('Review restoring Ticket price');
    assert(await button('Apply 1 input').isDisabled());
    await click('Run checks');
    assert.match(await desk.innerText(),/Now 2 of 4.*Proposed 4 of 4 passed/);
    await click('Apply 1 input');
    assert.equal(await run(()=>valueAt(4,4)),'1350');
    await press('Control+z');assert.equal(await run(()=>serializeBook()),initial);
    await run(()=>storageState.pending);
    await p.reload();await p.waitForFunction(()=>window.khartoumReady);
    assert.equal(await desk.count(),0);
    await go('Settlement!E5');await menu('Review','Ask Khartoum…');
    const ask=desk.getByLabel('Ask Khartoum',{exact:true});
    await ask.fill('¿Por qué cambió E5?');await ask.press('Enter');
    assert.equal(await desk.getByLabel('Formula cell',{exact:true}).inputValue(),'Settlement!E5');
    await click('Use earlier Encore');
    await click('Explain change');assert.match(await desk.locator('.problem').innerText(),/Allow formula access/);
    await desk.getByRole('checkbox',{name:/Allow formula access/}).check();await click('Explain change');
    await button('Ticket price').waitFor({timeout:30000});
    await click('Paid seats');assert.equal(await desk.locator('.ch-restore b').innerText(),'$900.00');
    await click('New comparison');
    assert.equal(await desk.getByRole('checkbox',{name:/Allow formula access/}).isChecked(),false);
    await button('Use earlier Encore').waitFor();
    await click('Back to Ask');assert.equal(await ask.inputValue(),'¿Por qué cambió E5?');
    assert.deepEqual(traffic,[]);
  }finally{fs.rmSync(folder,{recursive:true,force:true})}
});
