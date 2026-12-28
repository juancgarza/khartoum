'use strict';
const fs=require('node:fs'),path=require('node:path');
require('./harness.cjs')('Detect stale receipts, replay a saved refresh check and compare trial inputs',
async({p,run,assert,openFile})=>{
  const requests=[];p.on('request',req=>{if(/^https?:/i.test(req.url()))requests.push(req.url())});
  await openFile('House-Close.xlsx',fs.readFileSync(path.resolve(__dirname,'../examples/House-Close.xlsx')));
  await p.waitForFunction(()=>book.name==='House-Close');
  const step={tool:'check_refresh',args:{table:'Receipts'}};
  const job={format:'khartoum.recipe/v1',steps:[step]};
  const simulate=await run(job=>{
    const session=agentSession({sheets:['TicketInput','Receipts'],tools:['preview_inputs','check_refresh']});
    const proposal=session.call('preview_inputs',{edits:[{address:'TicketInput!D2',value:10}],watch:['Receipts!F2']}).proposal;
    const trial=session.checkPlan(proposal,job);
    const replay=session.call('check_refresh',job.steps[0].args);
    return [trial.before.checks.failed,trial.after.checks.failed,replay.failed];
  },job);
  assert.deepEqual(simulate,[0,2,0]);
  const work=p.locator('.agent-workbench[open]');
  const button=name=>work.getByRole('button',{name,exact:true});
  const click=name=>button(name).click();
  const field=name=>work.getByLabel(name,{exact:true});
  const shot=async name=>{
    if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:process.env.AUDIT_OUT+'/freshness-'+name+'.png'});
  };
  const save=async label=>{
    const pending=p.waitForEvent('download');await click(label);
    return JSON.parse(fs.readFileSync(await (await pending).path()));
  };
  const original=await run(()=>{
    const source=book.sheets.find(s=>s.name==='TicketInput');
    change(()=>put(source,3,1,'10'));
    switchTo(book.sheets.findIndex(s=>s.name==='Receipts'));select(3,1);
    return serializeBook();
  });
  await p.click('#agent');await click('Recipes');
  await field('Check to add').selectOption('check_refresh');
  assert.match(await field('Linked result').locator('option:checked').innerText(),/Receipts/);
  await click('Add step');
  const recipe=await save('Save recipe');
  assert.deepEqual(recipe.steps.at(-1),step);
  await click('Run recipe');await button('Save results').waitFor();
  assert.match(await work.locator('.aw-verdict').innerText(),/64 of 66 checks passed · 2 to review/);
  const result=await save('Save results');
  assert.deepEqual(result.steps.at(-1).result.items,[{address:'Receipts!D2',kind:'value'},{address:'Receipts!F2',kind:'value'}]);
  assert.equal(await run(()=>serializeBook()),original);
  await work.getByText('Receipts!F2',{exact:true}).last().scrollIntoViewIfNeeded();await shot('stale');
  await click('Edit recipe');
  await work.locator('input[type=file]').setInputFiles({name:'Receipts.khrecipe.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify(job))});
  await p.waitForFunction(()=>document.querySelectorAll('.aw-checks li').length===1);
  await click('Run recipe');await button('Save results').waitFor();
  await shot('check');
  await click('Preview refresh');await click('Preview changes');await click('Use current recipe');
  assert(await button('Apply refresh').isDisabled());
  await click('Run checks');
  assert.match(await work.locator('.aw-plan-checks [role=status]').innerText(),/Now 64 of 66.*Proposed 66 of 66 passed/);
  await click('Back');await button('Save results').waitFor();
  await work.getByRole('button',{name:'Receipts!F2',exact:true}).click();
  await work.waitFor({state:'detached'});
  assert.deepEqual(await run(()=>[current().name,a.x,a.y,valueAt(5,1)]),['Receipts',5,1,'144']);
  await run(()=>refreshQueries([current()]));
  assert.deepEqual(await run(()=>[valueAt(5,1),agentSession().call('check_refresh',{table:'Receipts'}).ok]),['180',true]);
  await p.click('#undo');
  assert.equal(await run(()=>agentSession().call('check_refresh',{table:'Receipts'}).failed),2);
  assert.deepEqual(requests,[]);
},{offline:true});
