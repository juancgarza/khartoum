'use strict';
const fs=require('node:fs'),os=require('node:os'),path=require('node:path');
const {pathToFileURL}=require('node:url');
const guideFile=require('./guide-file.cjs');

require('./harness.cjs')('Portable Penny · no network, narrow and desktop review, apply, undo, reopen and ask',
async({p,run,assert,press,menu,file})=>{
  const folder=fs.mkdtempSync(path.join(os.tmpdir(),'kh-penny-'));
  try{
    const outbound=[];
    p.on('request',r=>{if(/^https?:/i.test(r.url()))outbound.push(r.url())});
    await p.context().setOffline(true);
    const guide=guideFile(file,folder,'rounding');
    const desk=p.locator('.agent-workbench[open]');
    const button=name=>desk.getByRole('button',{name,exact:true});
    const click=name=>button(name).click({timeout:5000});
    await p.goto(pathToFileURL(guide).href);
    await button('Compare totals').waitFor({timeout:6000});
    const initial=await run(()=>serializeBook());
    assert.deepEqual(await desk.locator('.rn-amounts strong').allTextContents(),['2.49','2.48','2.49']);
    for(const width of [390,768,1200]){
      await p.setViewportSize({width,height:810});
      assert(await desk.evaluate(el=>[el,el.querySelector('.aw-view'),el.querySelector('.rn-fields')].every(n=>n.scrollWidth<=n.clientWidth+1)));
      if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:path.join(process.env.AUDIT_OUT,'penny-'+width+'.png')});
    }
    await click('Preview rounded column');
    assert(await button('Apply 1 column').isDisabled());
    await click('Run checks');
    assert.match(await desk.innerText(),/Now 0 of 2.*Proposed 2 of 2 passed/);
    assert.equal(await run(()=>serializeBook()),initial);
    await click('Apply 1 column');
    assert.deepEqual(await run(()=>[valueAt(4,11),valueAt(5,11),valueAt(8,11)]),['2.475','2.49','MATCH']);
    await press('Control+z');assert.equal(await run(()=>serializeBook()),initial);
    await run(()=>storageState.pending);
    await p.reload();await p.waitForFunction(()=>window.khartoumReady);
    assert.equal(await desk.count(),0);
    await menu('Review','Ask Khartoum…');
    const ask=desk.getByLabel('Ask Khartoum',{exact:true});
    await ask.fill("Why don't the amounts in E9:E11 add up to H5?");await ask.press('Enter');
    assert.match(await desk.locator('.aq-results').innerText(),/Rounding each line gives 0\.01 more.*2\.49 by line.*2\.48 at the end.*matches/s);
    await desk.getByText('See the totals and contributing cells',{exact:true}).click();
    assert.match(await desk.locator('.aq-results').innerText(),/Tickets!E10/);
    assert.deepEqual(outbound,[]);
  }finally{fs.rmSync(folder,{recursive:true,force:true})}
});
