'use strict';
const fs=require('node:fs'),os=require('node:os'),path=require('node:path');
const {pathToFileURL}=require('node:url');
const guideFile=require('./guide-file.cjs');

require('./harness.cjs')('Portable receipt walkthrough · open, look up, test, approve, undo and reopen',
async({p,run,assert,press,menu,file})=>{
  const folder=fs.mkdtempSync(path.join(os.tmpdir(),'kh-ask-'));
  try{
    const outbound=[];
    p.on('request',request=>{if(/^https?:/i.test(request.url()))outbound.push(request.url())});
    await p.context().setOffline(true);
    const guide=guideFile(file,folder);
    const desk=p.locator('.agent-workbench[open]'),question=desk.getByLabel('Ask Khartoum',{exact:true});
    const button=name=>desk.getByRole('button',{name,exact:true});
    const click=name=>button(name).click({timeout:5000});
    const shot=async name=>{
      if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:process.env.AUDIT_OUT+'/guide-'+name+'.png'});
    };
    await p.goto(pathToFileURL(guide).href);
    await question.waitFor({timeout:6000});
    const snap=()=>run(()=>[serializeBook(),undo.length]);
    const original=await snap();
    const values=()=>run(()=>[current().name,valueAt(2,2),valueAt(4,2)]);
    assert.deepEqual(await values(),['Orders','2','48']);
    const verify=async (step,text)=>{
      assert.equal(await question.inputValue(),text);
      assert((await desk.locator('.aq-guide').innerText()).includes(step+' / 4'));
      assert.equal(await desk.getByLabel('Allow formula text and formula previews').isChecked(),false);
      assert.deepEqual(await snap(),original);
      assert.equal(await desk.locator('.problem').innerText(),'');
    };
    await verify(1,'What is Gross for Receipt VS-1002?');await shot('start');
    await click('Ask');
    assert.match(await desk.locator('.aq-results').innerText(),/Gross · \$48.*Orders!E3/s);
    await verify(2,'What if Seats were 5?');await click('Ask');
    await verify(3,'Check Gross is 120');
    assert.match(await desk.locator('.aq-results').innerText(),/Gross · \$48 → \$120.*Orders!C3.*Orders!E3/s);
    await shot('change');
    await click('Ask');await verify(4,'');
    assert.match(await desk.locator('.aq-results').innerText(),/0 of 1 checks passed/);
    await shot('check');
    await click('Review with checks');
    assert(await button('Apply 1 input').isDisabled());
    await click('Run checks');
    assert.match(await desk.innerText(),/Now 0 of 1.*Proposed 1 of 1 passed/s);
    assert.deepEqual(await snap(),original);
    await click('Apply 1 input');
    assert.deepEqual(await values(),['Orders','5','120']);
    await press('Control+z');assert.deepEqual(await snap(),original);
    await run(()=>storageState.pending);
    await p.reload();assert.equal(await desk.count(),0);
    await menu('Review','Ask Khartoum…');await click('Try the receipt walkthrough');
    await verify(1,'What is Gross for Receipt VS-1002?');
    await click('End walkthrough');assert.equal(await question.inputValue(),'');
    assert.equal(await button('End walkthrough').count(),0);
    assert.deepEqual(outbound,[]);
  }finally{fs.rmSync(folder,{recursive:true,force:true})}
});
