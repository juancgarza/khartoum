'use strict';
const fs=require('node:fs'),os=require('node:os'),path=require('node:path');
const {pathToFileURL}=require('node:url'),guideFile=require('./guide-file.cjs');
require('./harness.cjs')('Intermission · offline guide, proposed rate, checks, undo and a new session',
async({p,file,run,menu,assert,press})=>{
  const folder=fs.mkdtempSync(path.join(os.tmpdir(),'kh-issues-')),network=[];
  p.on('request',r=>{if(/^https?:/i.test(r.url()))network.push(r.resourceType())});
  try{
    await p.context().setOffline(true);
    const page=guideFile(file,folder,'issues');
    const desk=p.locator('.agent-workbench[open]'),button=name=>desk.getByRole('button',{name,exact:true});
    const click=name=>button(name).click(),field=name=>desk.getByLabel(name,{exact:true});
    const shot=async name=>{
      if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:path.join(process.env.AUDIT_OUT,'guide-issues-'+name+'.png')});
    };
    await p.goto(pathToFileURL(page).href);
    const allow=button('Allow formula access and trace');
    await allow.waitFor({timeout:45000});
    const original=await run(()=>serializeBook());
    assert.match(await desk.innerText(),/cashier confirmed 18 pesos/);
    assert.equal(await desk.locator('.it-list').count(),0);
    await shot('start');await allow.click();
    await button('Trace Statement!E5').waitFor();
    await field('Value to try').fill('18');await field('Expected result').fill('4380');
    await shot('preview');await click('Preview input');
    await field('Allow formula access for these checks').check();await click('Run checks');
    assert.match(await desk.locator('.aw-verdict').textContent(),/72 of 72 passed/);
    assert.equal(await run(()=>serializeBook()),original);
    await click('Apply 1 input');await desk.waitFor({state:'hidden'});
    assert.equal(await run(()=>valueAt(4,4)),'4380');
    await press('Control+z');assert.equal(await run(()=>serializeBook()),original);
    await menu('Review','Trace issues…');
    await field('Trace scope').selectOption({label:'Statement'});
    await allow.click();await desk.locator('.it-summary').waitFor();
    assert.match(await desk.innerText(),/Partial trace/);
    assert.doesNotMatch(await desk.innerText(),/Shows!|Test a shared input/);
    assert.equal(await run(()=>serializeBook()),original);
    await press('Escape');
    // A fresh tool session must not inherit access from the guide.
    const visible=await run(()=>agentSession().tools().map(t=>t.name));
    assert(!visible.includes('trace_issues'));
    assert.deepEqual(network,[]);
  }finally{fs.rmSync(folder,{recursive:true,force:true})}
},{offline:true});
