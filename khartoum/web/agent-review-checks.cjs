'use strict';
const fs=require('node:fs'),{join}=require('node:path');
require('./harness.cjs')('Compare a proposal with separate signed checks before applying, recheck on commit and undo',
async({run,p,press,assert,menu,openFile})=>{
  const desk=p.locator('.agent-workbench[open]'),btn=name=>desk.getByRole('button',{name,exact:true});
  const click=name=>btn(name).click(),problem=()=>desk.locator('.problem').textContent();
  const file=name=>fs.readFileSync(join(__dirname,'../examples',name));
  const sample=name=>JSON.parse(file(name));
  const plan=sample('Turnstile.khplan.json'),recipe=sample('Turnstile.khrecipe.json');
  const cells=(...checks)=>({format:recipe.format,steps:[{tool:'check_cells',args:{checks}}]});
  const open=async(data,already=false)=>{
    if(!already)await menu('Review','Agent workbench…');
    await click('Review proposal');await desk.getByLabel('Proposal JSON').fill(JSON.stringify(data));await click('Check proposal');
    assert.equal(await problem(),'');
  };
  const choose=async data=>{
    const file=p.waitForEvent('filechooser');await click('Check with recipe…');
    await (await file).setFiles({name:'acceptance.khrecipe.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify(data))});
    await btn('Remove checks').waitFor();
  };
  const shot=async tag=>{if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:join(process.env.AUDIT_OUT,'proposal-'+tag+'.png')})};
  const snapshot=()=>run(()=>[serializeBook(),undo.length,model.lastCalculation]);
  const score=()=>desk.locator('.aw-plan-checks [role=status]').textContent({timeout:5000});
  const report=desk.getByRole('table',{name:'Proposal checks'});
  const apply=btn('Apply 2 inputs');
  await run(()=>{loadBook(turnstileWorkbook());select(3,11)});
  const original=await snapshot();
  await open(plan);assert(await apply.isEnabled());
  await choose({...recipe,steps:[{tool:'overview'}]});
  await p.waitForFunction(()=>document.querySelector('.agent-workbench .problem')?.textContent);
  assert.match(await problem(),/only checks/);assert(await apply.isDisabled());
  await click('Remove checks');assert(await apply.isEnabled());
  const mixed=cells({address:'Box!D12',expected:14},{address:'Box!D15',expected:18});
  await choose(mixed);await btn('Run checks').waitFor();assert(await apply.isDisabled());
  await click('Run checks');assert.match(await score(),/Now 1 of 2.*Proposed 1 of 2/);
  assert.match(await report.innerText(),/Now.*Box!D15.*Proposed.*Box!D12.*New failures.*1/s);
  assert(await apply.isDisabled());await shot('regression');
  await choose(recipe);await btn('Run checks').waitFor();assert(await apply.isDisabled());
  assert.match(await desk.getByRole('list',{name:'Selected checks'}).innerText(),/Bookings.*Settled.*Gross.*Paid/s);
  await shot('select');await click('Run checks');assert.match(await score(),/Now 8 of 10.*Proposed 10 of 10/);
  assert(await apply.isEnabled());assert.match(await report.innerText(),/Box!F12, Box!F15/);
  await shot('ready');assert.deepEqual(await snapshot(),original);
  const download=p.waitForEvent('download');await click('Save comparison');
  const raw=fs.readFileSync(await (await download).path(),'utf8');
  assert.equal(JSON.parse(raw).after.passed,10);assert.doesNotMatch(raw,/Arcade|Box!|4459|Bank!|actual|expected/);
  await choose({...recipe,steps:[]});
  await p.waitForFunction(()=>document.querySelector('.agent-workbench .problem')?.textContent);
  assert(await apply.isDisabled());assert.equal(await report.count(),0);
  await choose(recipe);await click('Run checks');await apply.click();
  await desk.waitFor({state:'detached'});
  assert.deepEqual(await run(()=>[undo.length,raw(3,11),raw(3,14),valueAt(7,4)]),[original[1]+1,'18','18','0']);
  await press('Control+z');assert.equal((await snapshot())[0],original[0]);

  // A mismatch in the check receipt itself, even with identical calculation
  // results, must prevent saving, including inside the commit transaction.
  const rollback=await run(({plan,recipe})=>{
    const state=()=>[serializeBook(),undo.length],before=state();
    const attempt=where=>{
      const review=reviewAgentPlan(plan);review.requirement={job:recipe};
      if(where!=='pending')checkedAgentProposal(review);
      if(where!=='pending')review.requirement.results[where].steps[0].result.repeated=42;
      try{applyAgentPlan(review);return 'applied'}catch(e){return e.message}
    };
    const errors=['pending','before','after'].map(attempt);
    return {before,after:state(),errors};
  },{plan,recipe});
  assert.match(rollback.errors[0],/pass the selected checks/);assert.match(rollback.errors[1],/changed/);
  assert.match(rollback.errors[2],/rolled back/);assert.deepEqual(rollback.after,rollback.before);

  // The check uses the original saved Excel results, also when the new
  // trial is different. An unrelated edit must never refresh the baseline.
  await openFile('Turnstile.xlsx',file('Turnstile.xlsx'));
  await p.waitForFunction(()=>book.importKind==='xlsx');
  await open(plan);await choose({format:recipe.format,steps:[{tool:'check_excel',args:{requireMatch:true}}]});
  await click('Run checks');assert.match(await score(),/to review/);
  assert(await apply.isDisabled());await press('Escape');

  await run(()=>loadBook(continuityWorkbook()));
  await menu('Review','Agent workbench…');await click('Recipes');
  await desk.locator('input[type=file]').setInputFiles({name:'Rules.khrecipe.json',mimeType:'application/json',
    buffer:file('Continuity-Rules.khrecipe.json')});
  await desk.locator('.aw-checks').getByText('Check table',{exact:true}).waitFor();
  await open(sample('Continuity.khplan.json'),true);
  await click('Use current recipe');await click('Run checks');
  assert.match(await score(),/Now 2 of 6.*Proposed 6 of 6/);await shot('formulas');
  await p.setViewportSize({width:358,height:754});await shot('phone');
  assert(await desk.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  assert(await report.evaluate(el=>el.parentElement.scrollWidth<=el.parentElement.clientWidth+1));
  await click('Apply 3 formulas');await desk.waitFor({state:'detached'});
  assert.equal(await run(()=>valueAt(5,4)),'0');
  await press('Control+z');await p.setViewportSize({width:1250,height:810});
  assert.equal(await run(()=>valueAt(5,4)),'360');

  await run(()=>loadBook({name:'Divide',index:0,sheets:[sheet('Data',[['2','=6/A1']])]}));
  const error=await run(()=>agentSession().call('preview_inputs',{edits:[{address:'Data!A1',value:0}],watch:['Data!B1']}).proposal);
  await open(error);const change=btn('Apply 1 input'),ack=desk.getByLabel('I’ve reviewed the new errors');
  await choose(cells({address:'Data!A1',expected:2}));await click('Run checks');await ack.check();
  assert(await change.isDisabled());await ack.uncheck();
  await choose(cells({address:'Data!B1',rule:'error',expected:'#DIV/0!'}));await click('Run checks');
  assert.match(await score(),/Proposed 1 of 1/);assert(await change.isDisabled());
  await ack.check();assert(await change.isEnabled());await press('Escape');
  assert.equal(await run(()=>valueAt(1,0)),'3');
});
