'use strict';
const fs=require('node:fs'),{resolve}=require('node:path');
require('./harness.cjs')('Record tasks follow the row after a sort. Reviewed proposals pin a key, recalculate, undo and export',
async({p,go,menu,run,press,assert,exportFile,openFile})=>{
  const desk=p.locator('.agent-workbench[open]'),btn=name=>desk.getByRole('button',{name,exact:true});
  const click=name=>btn(name).click({timeout:4000}),field=name=>desk.getByLabel(name,{exact:true});
  const problem=()=>desk.locator('.problem').textContent(),snapshot=()=>run(()=>[serializeBook(),undo.length]);
  const requests=[];p.on('request',r=>{if(/^https?:/.test(r.url()))requests.push(r.url())});
  const shot=async tag=>{
    if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:process.env.AUDIT_OUT+'/record-'+tag+'.png'});
  };
  async function save(title){
    const saved=p.waitForEvent('download');await click(title);return JSON.parse(fs.readFileSync(await (await saved).path()));
  }
  const check=resolve(__dirname,'../examples/Matinee-Record.khrecipe.json');
  await run(()=>loadBook(matineeWorkbook()));await go('Orders!E3');
  const old=await snapshot();
  await menu('Data','Find record…');
  assert.equal(await field('Record table').inputValue(),'BoxOffice');
  assert.equal(await field('Key field').inputValue(),'Receipt');
  assert.equal(await field('Exact key').inputValue(),'VS-1002');
  await click('Look up');assert.equal(await problem(),'');
  assert.match(await desk.innerText(),/One match.*Row 3.*Circle.*\$48/s);
  await shot('found');
  await field('Check Date').uncheck();await click('Add record check');
  const recipe=await save('Save recipe');
  const wanted=require('../examples/Matinee-Record.khrecipe.json');
  const baseline=structuredClone(wanted);baseline.steps[0].args.checks[1].expected=2;baseline.steps[0].args.checks[3].expected=48;
  assert.deepEqual(recipe,baseline);
  await click('Run recipe');await btn('Save results').waitFor({timeout:5000});
  assert.match(await desk.innerText(),/4 of 4.*Row 3.*Orders!E3/s);await press('Escape');
  assert.deepEqual(await snapshot(),old);
  await p.click('#agent');await click('Find record');await click('Look up');await click('What if…');
  await field('Scenario').selectOption('seek');assert.equal(await field('Change field').inputValue(),'Seats');
  assert.equal(await field('Watch field').inputValue(),'Gross');
  await field('New value or goal').fill('120');await shot('seek');await click('Preview record');
  assert.equal(await problem(),'');assert.match(await desk.innerText(),/Matched record.*VS-1002.*Orders!F3.*Orders!C3.*\$120/s);
  const plan=await save('Save proposal');assert.equal(plan.format,'khartoum.record/v1');
  assert.equal(plan.edits[0].to,5);await click('Back');assert.match(await desk.innerText(),/One match/);
  await press('Escape');assert.deepEqual(await snapshot(),old);
  await run(()=>sortTable(tableAt(),5,-1));const sorted=await snapshot();
  const showPlan=async item=>{
    await click('Review proposal');await field('Proposal JSON').fill(JSON.stringify(item));await click('Check proposal');
  };
  await p.click('#agent');await showPlan(plan);assert.match(await problem(),/moved/);
  await click('Recipes');
  await desk.locator('input[type=file]').setInputFiles({name:'Order.khrecipe.json',
    mimeType:'application/json',buffer:Buffer.from(JSON.stringify(recipe))});
  await click('Run recipe');await btn('Save results').waitFor({timeout:5000});
  assert.match(await desk.innerText(),/4 of 4.*Row 22.*Orders!E22/s);await shot('after-sort');
  await press('Escape');assert.deepEqual(await snapshot(),sorted);
  await go('Orders!F22');await menu('Data','Find record…');
  assert.equal(await field('Exact key').inputValue(),'VS-1002');
  await click('Look up');await click('What if…');await field('New value or goal').fill('5');
  await click('Preview record');assert.equal(await problem(),'');
  await desk.locator('.aw-plan-checks input[type=file]').setInputFiles(check);
  await btn('Run checks').waitFor({timeout:4000});assert(await btn('Apply 1 input').isDisabled());
  await click('Run checks');assert.equal(await problem(),'');assert.match(await desk.innerText(),/2 of 4.*4 of 4 passed/s);
  await shot('checked');const reviewed=await snapshot();
  await click('Apply 1 input');assert.equal(await desk.count(),0);
  const read=()=>run(()=>[raw(5,21),valueAt(2,21),valueAt(4,21)]);
  const expected=['VS-1002','5','120'];assert.deepEqual(await read(),expected);
  await press('Control+z');assert.deepEqual(await snapshot(),reviewed);
  await press('Control+y');assert.deepEqual(await read(),expected);
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/MatineeRecord.xlsx',bytes);
  await openFile('Sorted.xlsx',bytes);await p.waitForFunction(()=>book.name==='Sorted');
  await go('Orders!F22');assert.deepEqual(await read(),expected);
  await p.setViewportSize({width:390,height:844});await run(()=>agentWorkbench('record'));
  await field('Key field').selectOption('Section');await click('Look up');assert.match(await problem(),/More than one/);
  await click('Add key');await click('Look up');assert.equal(await problem(),'');
  assert.match(await desk.innerText(),/One match.*Row 22/s);
  assert(await desk.evaluate(d=>d.scrollWidth<=d.clientWidth+1));
  await shot('mobile');await click('Add lookup');
  const saved=await save('Save recipe');assert.equal(saved.steps[0].tool,'read_record');assert.equal(saved.steps[0].args.keys.length,2);
  assert.deepEqual(requests,[]);
});
