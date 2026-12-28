'use strict';
const fs=require('node:fs'),os=require('node:os'),path=require('node:path');
const {pathToFileURL}=require('node:url'),guideFile=require('./guide-file.cjs');
require('./harness.cjs')('Portable Target · approvals, pinned price, exact alternative, Spanish Ask, offline and Undo',
async({p,file,run,menu,assert,press,go})=>{
  const folder=fs.mkdtempSync(path.join(os.tmpdir(),'kh-target-'));
  const requests=[];
  p.on('request',r=>{if(/^https?:/i.test(r.url()))requests.push(r.resourceType())});
  try{
    await p.context().setOffline(true);
    const guide=guideFile(file,folder,'target');
    const desk=p.locator('.agent-workbench[open]'),btn=name=>desk.getByRole('button',{name,exact:true});
    const click=name=>btn(name).click();
    await p.goto(pathToFileURL(guide).href);
    await btn('Review 1 edit').waitFor({timeout:45000});
    const initial=await run(()=>serializeBook());
    const answer=desk.locator('.ch-answer');
    assert.match(await answer.innerText(),/1,350\.00/);
    assert.match(await answer.innerText(),/3 of 8 combinations/);
    for(const width of [320,360,390,640,768,1200]){
      await p.setViewportSize({width,height:820});
      const fit=await desk.evaluate(el=>[el,el.querySelector('.aw-view'),el.querySelector('.ch-body'),
        ...el.querySelectorAll('.aw-modes button, .ch-choices label, .ch-answer, .ch-fields, form')].map(n=>n.scrollWidth-n.clientWidth));
      if(process.env.AUDIT_OUT&&process.env.SHOTS)await p.screenshot({path:path.join(process.env.AUDIT_OUT,'target-'+width+'.png')});
      assert.ok(Math.max(...fit)<=1,JSON.stringify({width,fit}));
    }
    const price=desk.getByLabel('Allow restoring Ticket price');
    await price.uncheck();await click('Find fewest edits');
    await answer.filter({hasText:'No match'}).waitFor();
    assert.match(await answer.innerText(),/1,152\.00/);
    await price.check();await desk.getByLabel('Target rule').selectOption('equal');
    await click('Find fewest edits');await btn('Review 3 edits').waitFor();
    await click('Review 3 edits');assert(await btn('Apply 3 inputs').isDisabled());
    await click('Run checks');await click('Apply 3 inputs');await desk.waitFor({state:'hidden'});
    assert.equal(await run(()=>valueAt(4,4)),'1200');await press('Control+z');
    assert.equal(await run(()=>serializeBook()),initial);
    await run(()=>storageState.pending);await p.reload();await p.waitForFunction(()=>window.khartoumReady);
    assert.equal(await desk.count(),0);
    await go('Settlement!E5');await menu('Review','Ask Khartoum…');
    const ask=desk.getByLabel('Ask Khartoum',{exact:true});
    await ask.fill('¿Cómo podemos recuperar al menos 1200 en E5?');await ask.press('Enter');
    await click('Use earlier Encore');await click('Explain change');
    assert.match(await desk.locator('.problem').innerText(),/Allow formula access/);
    await desk.getByRole('checkbox',{name:/Allow formula access/}).check();await click('Explain change');
    await btn('Review 1 edit').waitFor({timeout:45000});
    assert.match(await answer.innerText(),/1,350\.00/);
    assert.deepEqual(requests,[]);
  }finally{fs.rmSync(folder,{recursive:true,force:true})}
});
