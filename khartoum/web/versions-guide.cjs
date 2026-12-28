'use strict';
const fs=require('node:fs'),os=require('node:os'),path=require('node:path');
const {pathToFileURL}=require('node:url');
const guideFile=require('./guide-file.cjs');
require('./harness.cjs')('Portable record comparison · values, relative formulas, safe corrections and replay',
async({p,run,assert,press,menu,file})=>{
  const folder=fs.mkdtempSync(path.join(os.tmpdir(),'kh-changes-'));
  try{
    const outbound=[];
    p.on('request',request=>{if(/^https?:/i.test(request.url()))outbound.push(request.url())});
    await p.context().setOffline(true);
    const desk=p.locator('.agent-workbench[open]'),metrics=()=>desk.locator('.vr-counts b').allTextContents();
    const button=name=>desk.getByRole('button',{name,exact:true});
    const click=name=>button(name).click({timeout:6000});
    const compare=async()=>{
      await button('Compare records').focus();await press('Enter');
      await desk.locator('.vr-counts').waitFor({timeout:5500});
    };
    const shot=async name=>{
      if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:process.env.AUDIT_OUT+'/changes-'+name+'.png'});
    };
    const formulas=desk.getByLabel('Compare relative formulas too');
    const snap=()=>run(()=>[serializeBook(),undo.length]);
    const values=()=>run(()=>[current().name,valueAt(2,21),valueAt(4,21),valueAt(4,22)]);
    await p.goto(pathToFileURL(guideFile(file,folder,'changes')).href);
    await formulas.waitFor({timeout:7000});
    assert.equal(await formulas.isChecked(),false);
    assert.deepEqual(await values(),['Orders','5','120','54']);
    const original=await snap();
    assert.match(await desk.innerText(),/Original Matinee/);await shot('open');
    await compare();assert.deepEqual(await metrics(),['21 / 22','22','2','1']);
    await shot('first');
    await click('Edit comparison');await formulas.check();await compare();
    assert.deepEqual(await metrics(),['20 / 22','22','3','2']);
    assert.match(await desk.locator('.vr-detail').innerText(),/VS-1001.*Formula changed.*No formula/s);
    assert.equal(await button('Review restoring Gross').count(),0);
    await desk.locator('.vr-item').first().focus();await press('End');await click('Review restoring Seats');
    assert(await button('Apply 1 input').isDisabled());
    await click('Run checks');assert.match(await desk.innerText(),/Now 3 of 5.*Proposed 5 of 5 passed/s);
    assert.deepEqual(await snap(),original);
    await click('Apply 1 input');assert.deepEqual(await values(),['Orders','2','48','54']);
    await press('Control+z');assert.deepEqual(await snap(),original);
    await run(()=>storageState.pending);
    await p.reload();assert.equal(await desk.count(),0);
    await menu('Review','Compare records…');await click('Use original Matinee');await compare();
    await click('Open in recipes');assert.match(await desk.innerText(),/Original Matinee\.khartoum/);
    await click('Run recipe');await button('Edit recipe').waitFor({timeout:7000});
    assert.match(await desk.innerText(),/21 of 22 checks passed/);
    assert.deepEqual(await values(),['Orders','5','120','54']);
    assert.deepEqual(outbound,[]);
  }finally{fs.rmSync(folder,{recursive:true,force:true})}
},{offline:true});
