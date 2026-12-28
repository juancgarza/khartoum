'use strict';
const fs=require('node:fs'),os=require('node:os'),path=require('node:path');
const {pathToFileURL}=require('node:url'),guideFile=require('./guide-file.cjs');
require('./harness.cjs')('Offline Nightfall guide, one-use formula access, fixed deadline and Undo',
async({p,file,run,assert,press})=>{
  const folder=fs.mkdtempSync(path.join(os.tmpdir(),'kh-nightfall-')),requests=[];
  p.on('request',r=>{if(/^https?:/i.test(r.url()))requests.push(r.url())});
  try{
    await p.goto(pathToFileURL(guideFile(file,folder,'nightfall')).href);
    const desk=p.locator('.agent-workbench[open]');
    const click=name=>desk.getByRole('button',{name,exact:true}).click({timeout:28000});
    await desk.waitFor({timeout:30000});
    assert.equal(await p.inputValue('#address'),'E5');
    const permit=desk.getByRole('checkbox',{name:/Allow formula access/});
    assert(!await permit.isChecked());
    assert.match(await desk.innerText(),/Nightfall|three hours/);
    const snapshot=()=>run(()=>serializeBook()),before=await snapshot();
    const outcome=()=>run(()=>[raw(2,8),raw(2,9),valueAt(4,13),model.getCell(0,5,3).text,model.getCell(0,5,5).text]);
    assert.deepEqual(await outcome(),['5','9','3','46389.25','46389.375']);
    await permit.check();await click('Explain change');await click('Reach a target');
    assert.equal(await desk.getByLabel('Target result').inputValue(),'C5');
    await click('Find fewest edits');await click('Review 1 edit');
    await click('Run checks');
    await desk.getByText(/Proposed 4 of 4 passed/).first().waitFor();
    assert.equal(await snapshot(),before);
    await click('Apply 1 input');await desk.waitFor({state:'hidden'});
    assert.deepEqual(await outcome(),['5','6','0','46389.25','46389.25']);
    await press('Control+z');
    assert.equal(await snapshot(),before);
    assert.equal(await run(()=>agentSession().tools().some(t=>t.name==='preview_restore')),false);
    assert.deepEqual(requests,[]);
  }finally{fs.rmSync(folder,{recursive:true,force:true})}
},{offline:true});
