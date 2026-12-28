'use strict';
const fs=require('node:fs'),os=require('node:os'),path=require('node:path');
const {pathToFileURL}=require('node:url'),guideFile=require('./guide-file.cjs');
require('./harness.cjs')('Offline Standby guide, exact attendance, protected originals and Undo',
async({p,file,run,assert,press})=>{
  const folder=fs.mkdtempSync(path.join(os.tmpdir(),'kh-spills-')),requests=[];
  p.on('request',r=>{if(/^https?:/i.test(r.url()))requests.push(r.url())});
  try{
    const page=guideFile(file,folder,'spills');
    const win=p.locator('.spill-window');
    const field=name=>win.getByLabel(name,{exact:true}),button=name=>win.getByRole('button',{name,exact:true});
    await p.goto(pathToFileURL(page).href);
    await win.waitFor({timeout:30000});await p.waitForFunction(()=>document.fonts.status==='loaded');
    assert.equal(await p.inputValue('#address'),'A7');
    const text=()=>run(()=>serializeBook()),before=await text();
    assert.match(await win.innerText(),/3 obstructions/);
    if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:path.join(process.env.AUDIT_OUT,'spills-offline.png')});
    await button('Move formula…').click();assert.equal(await field('Target cell').inputValue(),'F7');
    await win.getByText('Check a result before moving').click();
    await field('Check cell').fill('I3');
    const preview=async n=>{
      await field('Expected number').fill(n);
      await button('Preview move').click();
      await p.waitForFunction(()=>!document.querySelector('.spill-window button[aria-label="Preview move"]').disabled);
      assert.equal(await text(),before);
    };
    await preview('430');assert(await button('Move formula').isDisabled());
    await preview('432');assert.match(await win.innerText(),/4 errors cleared · 0 new/);
    assert.match(await win.innerText(),/3 dependent formulas updated/);
    assert(await button('Move formula').isEnabled());await button('Move formula').click();
    await win.waitFor({state:'hidden'});
    const outcomes=()=>run(()=>[valueAt(8,2),valueAt(5,12),valueAt(1,8),raw(3,9),model.getCell(1,9,8).text]);
    assert.deepEqual(await outcomes(),['432','READY TO PRINT','Already printed','=""','18']);
    await press('Control+z');assert.equal(await text(),before);
    assert.deepEqual(await outcomes(),['#SPILL!','ON HOLD','Already printed','=""','#SPILL!']);
    assert.equal(await run(()=>agentSession().tools().some(t=>t.name==='inspect_spill')),false);
    assert.deepEqual(requests,[]);
  }finally{fs.rmSync(folder,{recursive:true,force:true})}
},{offline:true});
