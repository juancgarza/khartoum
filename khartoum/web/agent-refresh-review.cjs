'use strict';
const fs=require('node:fs'),{join}=require('node:path');
require('./harness.cjs')('Review a linked refresh, check formulas on a copy and commit or roll back as one edit',
async({p,run,assert,openFile,menu,press})=>{
  const requests=[];p.on('request',r=>{if(/^https?:/i.test(r.url()))requests.push(r.url())});
  const desk=p.locator('.agent-workbench[open]'),btn=name=>desk.getByRole('button',{name,exact:true});
  const click=name=>btn(name).click();
  const table=name=>desk.getByRole('table',{name});
  const snapshot=()=>run(()=>[serializeBook(),undo.length,model.lastCalculation]);
  const choose=async job=>{
    const file=p.waitForEvent('filechooser');await click('Check with recipe…');
    await (await file).setFiles({name:'close.khrecipe.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify(job))});
    await btn('Run checks').waitFor();
    assert(await btn('Apply refresh').isDisabled());
    await click('Run checks');
    return desk.locator('.aw-plan-checks [role=status]').textContent({timeout:4500});
  };
  const recipe=expected=>({format:'khartoum.recipe/v1',steps:[
    {tool:'check_refresh',args:{table:'Receipts'}},
    {tool:'check_cells',args:{checks:[{address:'Close!D5',expected}]}}
  ]});
  const shot=async tag=>{
    if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:join(process.env.AUDIT_OUT,'refresh-'+tag+'.png')});
  };
  await openFile('House-Close.xlsx',fs.readFileSync(join(__dirname,'../examples/House-Close.xlsx')));
  await p.waitForFunction(()=>book.name==='House-Close');
  await run(()=>change(()=>put(book.sheets[2],3,1,'10')));
  const original=await snapshot();
  await menu('Data','Preview refresh…');await click('Preview changes');
  assert.match(await desk.innerText(),/1 data row differs/);
  assert.match(await table('Linked result changes').innerText(),/Receipts!D2\s+8\s+10\s+\+2.*Receipts!F2\s+\$144\s+\$180\s+\+\$36/s);
  assert.match(await table('Other visible changes').innerText(),/Close!D5\s+\$1,514\s+\$1,550\s+\+\$36/);
  assert(await btn('Previous').isDisabled());await shot('preview');
  await click('Next');await click('Next');
  assert.match(await table('Other visible changes').innerText(),/Close!F19\s+REFRESH NEEDED\s+TOTALS MATCH/);
  assert(await btn('Next').isDisabled());
  await click('Back');await press('Escape');await desk.waitFor({state:'detached'});
  assert.deepEqual(await snapshot(),original);
  await p.click('#agent');await click('Preview refresh');await click('Preview changes');
  assert.match(await choose(recipe(1514)),/Now 65 of 67.*Proposed 66 of 67 passed.*1 to review/);
  assert(await btn('Apply refresh').isDisabled());
  assert.match(await table('Proposal checks').innerText(),/New failures.*1/);
  await shot('blocked');
  assert.match(await choose(recipe(1550)),/Now 64 of 67.*Proposed 67 of 67 passed/);
  assert(await btn('Apply refresh').isEnabled());
  const download=p.waitForEvent('download');await click('Save comparison');
  const raw=fs.readFileSync(await (await download).path(),'utf8');
  const report=JSON.parse(raw);
  assert.deepEqual([report.kind,report.edits,report.changed,report.after.ok],['refresh',2,22,true]);
  assert.doesNotMatch(raw,/TicketInput|Receipts|Close!|1514|1550|actual|expected/);
  assert.deepEqual(await snapshot(),original);await shot('ready');await click('Apply refresh');
  await desk.waitFor({state:'detached',timeout:7000});
  const state=()=>run(()=>[valueAt(3,4),valueAt(5,18),agentSession().call('check_refresh',{table:'Receipts'}).failed,undo.length]);
  assert.deepEqual(await state(),['1550','TOTALS MATCH',0,original[1]+1]);
  await menu('Data','Preview refresh…');await click('Preview changes');
  assert.equal(await btn('Apply refresh').count(),0);
  assert.match(await desk.innerText(),/up to date/);await press('Escape');
  await p.click('#undo');assert.deepEqual(await state(),['1514','REFRESH NEEDED',2,original[1]]);
  await p.click('#redo');assert.deepEqual(await state(),['1550','TOTALS MATCH',0,original[1]+1]);
  await p.click('#undo');
  const failures=await run(async job=>{
    const messages=[],review=()=>reviewAgentRefresh({table:'Receipts'});
    const reject=async(r,signal)=>{
      const snapshot=serializeBook(),history=undo.length;
      try{await applyReviewedRefresh(r,signal)}catch(error){messages.push(error.message)}
      if(serializeBook()!==snapshot||undo.length!==history)throw Error('Changed workbook on rejection.');
    };
    const stale=review();
    change(()=>put(book.sheets[0],10,1,'note'));
    await reject(stale);
    const stop=new AbortController(),cancel=review();
    stop.abort();await reject(cancel,stop.signal);
    const gate=review();
    gate.requirement={job};await reject(gate);
    runRefreshChecks(gate);gate.requirement.results.after.steps[0].result.checked=-1;await reject(gate);
    const changed=review();
    changed.test.results[0].cells.clear();await reject(changed);
    const race=review(),c=new AbortController();
    const pending=applyReviewedRefresh(race,c.signal);c.abort();
    try{await pending}catch(e){messages.push(e.message)}
    return messages;
  },recipe(1550));
  assert.equal(failures.length,6,JSON.stringify(failures));
  for(const [i,re] of [/changed/i,/cancel/i,/pass the selected checks/i,/rolled back/i,/rolled back/i,/cancel/i].entries())assert.match(failures[i],re);
  assert.deepEqual((await state()).slice(0,3),['1514','REFRESH NEEDED',2]);
  assert.deepEqual(requests,[]);
},{offline:true});
