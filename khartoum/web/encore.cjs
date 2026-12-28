'use strict';
const fs=require('node:fs'),{join,resolve}=require('node:path');
require('./harness.cjs')('Encore · two versions, all combinations, independent Excel evidence, typed restore and one undo',
async({p,run,press,assert,click,menu,exportFile,openFile,go})=>{
  const desk=p.locator('.agent-workbench[open]'),button=name=>desk.getByRole('button',{name,exact:true});
  const choose=name=>button(name).click({timeout:5000}),excel=()=>exportFile('Excel workbook (.xlsx)');
  const shot=async tag=>{if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:join(process.env.AUDIT_OUT,'encore-'+tag+'.png')})};
  const download=async name=>{
    const wait=p.waitForEvent('download');await choose(name);return fs.readFileSync(await (await wait).path());
  };
  const state=()=>run(()=>[...['A5','C5','E5'].map(key=>valueAt(...position(key))),
    ...[5,6,7].map(row=>model.getCell(1,row,3)?.text)]);
  const actual=['1440','360','1080','120','12','0.25'];
  const old=['1500','300','1200','100','15','0.2'],price=['1800','450','1350','120','15','0.25'];
  const noErrors=async()=>assert.equal(await run(()=>model.results.some(r=>[...r.cells.values()].some(v=>v.type===16))),false);
  const ready=async()=>{
    await desk.locator('.ch-results').waitFor({timeout:35000});
    assert.equal(await desk.locator('.ch-heading h3').textContent(),'Theater share');
    assert.match(await desk.innerText(),/8 of 8 matched in both files/);
    assert.equal(await desk.locator('.ch-restore b').innerText(),'$1,350.00');
    assert.deepEqual(await desk.locator('.ch-row b').allTextContents(),['−$255.50','+$209.50','−$74.00']);
  };
  const outbound=[];p.on('request',r=>{if(/^https?:/i.test(r.url()))outbound.push(r.url())});
  await p.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
  await run(()=>loadBook(encoreWorkbook(true)));await go('Settlement!E5');await noErrors();assert.deepEqual(await state(),old);
  const before=await excel(),original=await run(()=>serializeBook());
  await p.click('#file');await click('Example gallery…');
  const gallery=p.getByRole('dialog',{name:'Example gallery'});
  await gallery.getByRole('tab',{name:'Encore'}).click();
  await gallery.getByRole('button',{name:'Open example'}).click();await gallery.waitFor({state:'hidden'});
  await noErrors();assert.deepEqual(await state(),actual);await shot('settlement');
  const after=await excel(),current=await run(()=>serializeBook());
  const initial=await run(()=>undo.length);
  await menu('Review','Explain a change…');await choose('Explain change');
  assert.match(await desk.locator('.problem').innerText(),/Choose a baseline/);
  await choose('Use earlier Encore');await choose('Explain change');
  assert.match(await desk.locator('.problem').innerText(),/Allow formula access/);
  await desk.getByRole('checkbox',{name:/Allow formula access/}).check();await shot('setup');
  await choose('Explain change');await ready();await shot('effects');
  const recipe=JSON.parse(await download('Save recipe'));
  assert.match(await desk.locator('.ch-evidence').textContent(),/No saved Excel results/);
  assert.deepEqual(recipe.steps,[{tool:'explain_change',args:{address:'Settlement!E5',includeValues:true}}]);
  assert.doesNotMatch(JSON.stringify(recipe),/Encore|1200|1080|Inputs/);
  await choose('Paid seats');assert.equal(await desk.locator('.ch-restore b').innerText(),'$900.00');
  await choose('Distributor rate');assert.equal(await desk.locator('.ch-restore b').innerText(),'$1,152.00');
  await choose('All combinations (8)');assert.equal(await desk.locator('.ch-body tbody tr').count(),8);await shot('trials');
  const apply=async n=>{
    const label='Apply '+n+' input'+(n===1?'':'s');
    assert(await button(label).isDisabled());
    await choose('Run checks');
    assert.equal(await desk.locator('.problem').textContent(),'');
    assert.match(await desk.locator('.aw-plan-checks [role=status]').innerText(),/Proposed 4 of 4 passed/);
    assert(await button(label).isEnabled());await shot('review-'+n);
    await choose(label);await desk.waitFor({state:'hidden'});
  };
  await choose('Review restoring all inputs');assert(await button('Apply 3 inputs').isDisabled());
  await choose('Back');await choose('Contributions');await choose('Ticket price');
  await choose('Review restoring Ticket price');
  const job=JSON.parse(await download('Save checks')),plan=JSON.parse(await download('Save proposal'));
  assert.deepEqual(plan.edits,[{address:'Inputs!C6',from:12,to:15}]);
  assert.equal(job.steps[0].args.checks.at(-1).expected,1350);
  assert.equal(await run(()=>serializeBook()),current);assert.equal(await run(()=>undo.length),initial);
  await apply(1);assert.deepEqual(await state(),price);await noErrors();
  const reviewed=await excel();
  await press('Control+z');assert.deepEqual(await state(),actual);
  assert.equal(await run(()=>undo.length),initial);
  await openFile('Encore.xlsx',after);await p.waitForFunction(()=>book.importKind==='xlsx');await go('Settlement!E5');
  await menu('Review','Explain a change…');
  await desk.getByLabel('Baseline workbook').setInputFiles({name:'Earlier.xlsx',mimeType:'application/octet-stream',buffer:before});
  await desk.getByRole('checkbox',{name:/Allow formula access/}).check();
  await desk.getByRole('checkbox',{name:/Require matching saved results/}).check();
  await choose('Explain change');await ready();
  assert.match(await desk.locator('.ch-evidence').textContent(),/Both saved results match/);
  const strict=JSON.parse(await download('Save recipe')),evidence=await download('Excel report');
  assert.equal(strict.steps[0].args.requireSaved,true);
  await choose('All combinations (8)');await choose('Review restoring all inputs');
  await apply(3);assert.deepEqual(await state(),old);
  await press('Control+z');assert.deepEqual(await state(),actual);await noErrors();
  await openFile('Encore-Evidence.xlsx',evidence);await p.waitForFunction(()=>book.name==='Encore-Evidence');
  await noErrors();
  const report=await run(()=>({
    inputs:[6,7,8].map(row=>[4,5,6,7,8].map(col=>+model.getCell(0,row,col).text)),
    totals:[2,3,4,5].map(col=>+model.getCell(0,11,col).text),
    errors:[4,5].map(col=>+model.getCell(0,12,col).text),
    gaps:Array.from({length:8},(_,j)=>+model.getCell(2,j+6,7).text),
    sums:Array.from({length:6},(_,j)=>+model.getCell(3,j+6,5).text)
  }));
  assert.deepEqual(report.inputs,[[209.5,209.5,180,240,900],[-255.5,-255.5,-288,-225,1350],[-74,-74,-90,-60,1152]]);
  assert.deepEqual(report.totals,[1200,1080,-120,-120]);assert.deepEqual(report.errors,[0,0]);
  assert.deepEqual(report.gaps,Array(8).fill(0));assert.deepEqual(report.sums,Array(6).fill(-120));
  await shot('evidence');assert.deepEqual(outbound,[]);
  const json=o=>JSON.stringify(o,null,2)+'\n';
  for(const [file,contents] of [['Encore-Earlier.xlsx',before],['Encore.xlsx',after],['Encore-Reviewed.xlsx',reviewed],['Encore-Evidence.xlsx',evidence],
    ['Encore-Earlier.khartoum',original+'\n'],['Encore.khartoum',current+'\n'],['Encore-Changes.khrecipe.json',json(recipe)],
    ['Encore.khrecipe.json',json(job)],['Encore.khplan.json',json(plan)]]){
    if(process.env.AUDIT_OUT)fs.writeFileSync(join(process.env.AUDIT_OUT,file),contents);
    if(process.argv.includes('--write'))fs.writeFileSync(resolve(__dirname,'../examples',file),contents);
  }
},{offline:true});
