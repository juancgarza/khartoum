'use strict';
const fs=require('node:fs'),{join,resolve}=require('node:path');
require('./harness.cjs')('Trace issues · two sheets, grouped errors, shared inputs, exact target, review, undo and offline replay',
async({p,run,assert,press,click,menu,go,exportFile,openFile})=>{
  const desk=p.locator('.agent-workbench[open]'),btn=name=>desk.getByRole('button',{name,exact:true});
  const choose=name=>btn(name).click({timeout:6000}),field=name=>desk.getByLabel(name,{exact:true});
  const shot=async tag=>{if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:join(process.env.AUDIT_OUT,'issues-'+tag+'.png')})};
  const current=()=>run(()=>[serializeBook(),undo.length,model.lastCalculation]);
  const errors=()=>run(()=>agentSession({formulas:true}).call('trace_issues',{includeInputs:true}));
  const problem=()=>desk.locator('.problem').textContent();
  const download=async name=>{
    const wait=p.waitForEvent('download');await choose(name);return JSON.parse(fs.readFileSync(await (await wait).path()));
  };
  const ready=async text=>{
    await desk.locator('.it-summary,.problem:not(:empty)').first().waitFor({timeout:10000});
    assert.equal(await problem(),'');
    assert.match(await desk.locator('.it-summary').innerText(),text);
  };
  const layout=async(width,name)=>{
    await p.setViewportSize({width,height:895});
    const bad=await desk.evaluate(el=>[el,...el.querySelectorAll('.aw-view,.it-item,.it-body,.it-path,.it-actions,.it-settings,.it-heading,.it-meta,.it-try')]
      .filter(node=>node.scrollWidth>node.clientWidth+1).map(n=>[n.className,n.clientWidth,n.scrollWidth]));
    if(name||bad.length)await shot(name||('w'+width));
    assert.deepEqual(bad,[],JSON.stringify(bad));
  };
  const outbound=[];p.on('request',r=>{if(/^https?:/.test(r.url()))outbound.push(r.url())});
  await p.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
  await p.click('#file');await click('Example gallery…');
  const gallery=p.getByRole('dialog',{name:'Example gallery'});
  await gallery.getByRole('tab',{name:'Intermission'}).click();await shot('gallery');
  await gallery.getByRole('button',{name:'Open example'}).click();await gallery.waitFor({state:'hidden'});
  await go('Statement!E5');await shot('initial');
  const before=await current(),info=await errors();
  assert.deepEqual([info.issues,info.groups,info.starts,info.shared],[13,2,4,5]);
  assert.deepEqual(info.inputs,[{address:'Shows!D4',starts:4}]);
  assert.equal(info.items.reduce((n,row)=>n+row.count,0),13);
  const original=await exportFile('Excel workbook (.xlsx)');
  await menu('Review','Trace issues…');
  const start=async()=>{await choose('Allow formula access and trace');await ready(/13 errors in 2 groups/)};
  await layout(360,'setup-mobile');await layout(1320,'setup');await start();
  assert.equal(await desk.locator('.it-item').count(),2);
  await layout(1320,'groups');await layout(768);await layout(695);await layout(390);await layout(360,'mobile');await layout(1320);
  await choose('Open group · Shows!D6');await ready(/cells grouped under Shows!D6/);
  await shot('group');await choose('Next');await ready(/cells grouped/);await choose('Previous');await ready(/cells grouped/);
  await desk.locator('.it-list').getByRole('button',{name:/^All starts/}).first().click();
  await ready(/starting points/);await choose('All groups');await ready(/13 errors/);
  await choose('Trace Statement!E5');await ready(/4 starting points for Statement!E5/);
  assert.equal(await desk.locator('.it-path').count(),4);
  await layout(360,'paths-mobile');await layout(1320,'paths');
  await choose('Back');await ready(/13 errors/);
  assert.deepEqual(await current(),before);
  const preview=async v=>{
    await field('Value to try').fill(v);
    await field('Expected result').fill('4380');
    await choose('Preview input');assert.equal(await problem(),'');
    assert(await btn('Apply 1 input').isDisabled());
    await choose('Run checks');assert.match(await problem(),/Allow formula access/);
    await field('Allow formula access for these checks').check();
    await choose('Run checks');assert.equal(await problem(),'');
    assert.deepEqual(await current(),before);
  };
  // A plausible but wrong exchange rate clears all 13 errors. A separately
  // specified expected receipt still fails and keeps Apply unavailable.
  await preview('17');
  assert(await btn('Apply 1 input').isDisabled());
  assert.match(await desk.locator('.aw-verdict').innerText(),/1 to review/);
  await shot('blocked');await choose('Back');await start();
  await preview('18');assert(await btn('Apply 1 input').isEnabled());
  const report=await download('Save comparison');
  assert.equal(report.steps[0].before.trace.issues,13);
  assert.equal(report.steps[0].after.trace.issues,0);
  assert.equal(report.after.ok,true);assert.equal(report.before.failed,14);
  assert.doesNotMatch(JSON.stringify(report),/4380|Shows|Statement|Intermission/);
  const plan=await download('Save proposal'),checks=await download('Save checks');
  assert.deepEqual(plan.edits,[{address:'Shows!D4',from:0,to:18}]);
  assert.equal(plan.watch[0].to.value,4380);assert.equal(checks.steps[0].args.requireClean,true);
  await shot('checked');await choose('Apply 1 input');
  await desk.waitFor({state:'hidden'});assert.equal((await errors()).issues,0);
  assert.deepEqual(await run(()=>['A5','C5','E5','A8','C8','E8'].map(c=>valueAt(...position(c)))),['3980','400','4380','4500','520','1326.67']);
  const reviewed=await exportFile('Excel workbook (.xlsx)');
  await shot('fixed');await press('Control+z');
  assert.equal((await errors()).issues,13);assert.equal((await current())[0],before[0]);
  await menu('Review','Ask Khartoum…');
  const ask=field('Ask Khartoum');
  await ask.fill('¿De dónde viene el error en E5?');await choose('Ask');
  assert.match(await problem(),/Allow formula text/);
  await field('Allow formula text and formula previews').check();await choose('Ask');assert.equal(await problem(),'');
  assert.match(await desk.locator('.aq-results').innerText(),/2 starting points for Statement!E5/);
  assert.doesNotMatch(await desk.locator('.aq-results').innerText(),/Shows!/);
  await press('Escape');
  await menu('Review','Trace issues…');await start();await choose('Add zero-issue check');
  await choose('Run recipe');assert.match(await problem(),/formula access/);
  await desk.getByRole('checkbox',{name:/Allow formula access for issue tracing/}).check();
  await choose('Run recipe');await btn('Save results').waitFor();
  const receipt=await download('Save results');
  assert.equal(receipt.checks.failed,13);assert.equal(receipt.steps[0].result.groups,2);
  await press('Escape');
  await menu('Review','Trace issues…');await start();await choose('Open group · Shows!D6');
  await ready(/cells grouped/);await desk.locator('.it-path').first().getByRole('button',{name:'Shows!D6'}).click();
  await desk.waitFor({state:'hidden'});assert.deepEqual(await run(()=>[current().name,ref(a.x,a.y)]),['Shows','D6']);
  for(const [name,file,expected] of [['Intermission',original,13],['Intermission-Reviewed',reviewed,0]]){
    await openFile(name+'.xlsx',file);
    await p.waitForFunction(()=>importBaselines.has(importChecks.get(book)));
    assert.equal((await errors()).issues,expected);
    const check=await run(()=>agentSession({formulas:true}).call('trace_issues',{basis:'saved',requireClean:true}));
    assert.equal(check.issues,0);assert.equal(check.checked,16);assert.equal(check.ok,true);
    await run(()=>agentWorkbench('issues',{issueBasis:'saved'}));
    assert.equal(await field('Issues to trace').inputValue(),'saved');
    await choose('Allow formula access and trace');await ready(/0 differences/);await press('Escape');
  }
  const trace={format:checks.format,steps:[{tool:'trace_issues',args:{includeInputs:true}},{tool:'trace_issues',args:{address:'Statement!E5'}}]};
  const json=v=>JSON.stringify(v,null,2)+'\n';
  assert.deepEqual(outbound,[]);
  for(const [file,bytes] of [['Intermission.xlsx',original],['Intermission-Reviewed.xlsx',reviewed],
    ['Intermission.khartoum',before[0]+'\n'],['Intermission.khplan.json',json(plan)],
    ['Intermission.khrecipe.json',json(checks)],['Intermission-Trace.khrecipe.json',json(trace)]]){
    if(process.env.AUDIT_OUT)fs.writeFileSync(join(process.env.AUDIT_OUT,file),bytes);
    if(process.argv.includes('--write'))fs.writeFileSync(resolve(__dirname,'../examples',file),bytes);
  }
},{offline:true});
