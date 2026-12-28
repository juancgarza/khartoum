'use strict';
const fs=require('node:fs');
require('./harness.cjs')('Build, review, run and repeat read-only agent recipes',
async({p,assert,run,go,press,openFile,exportFile})=>{
  const work=p.locator('.agent-workbench[open]');
  const btn=name=>work.getByRole('button',{name,exact:true});
  const click=name=>btn(name).click();
  const field=name=>work.getByLabel(name,{exact:true});
  const problem=work.locator('.problem');
  const shot=async name=>{
    if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:process.env.AUDIT_OUT+'/'+name+'.png'});
  };
  const source=()=>run(()=>serializeBook());
  const requests=[];p.on('request',req=>{if(/^https?:/.test(req.url()))requests.push(req.url().split(':')[0])});
  const save=async label=>{
    const pending=p.waitForEvent('download');await click(label);
    const file=await pending;
    assert.equal(file.suggestedFilename(),label==='Save recipe'?'Khartoum.khrecipe.json':'Khartoum.results.json');
    return JSON.parse(fs.readFileSync(await file.path()));
  };
  const load=async job=>{
    await work.locator('input[type=file]').setInputFiles({name:'Weekly.khrecipe.json',
      mimeType:'application/json',buffer:Buffer.from(typeof job==='string'?job:JSON.stringify(job))});
  };
  const results=async()=>{
    await click('Run recipe');await btn('Save results').waitFor({timeout:9000});
    return save('Save results');
  };
  const format='khartoum.recipe/v1',recipe=(...steps)=>({format,steps});
  await run(()=>loadBook(projectorWorkbook()));await go('G5');
  const original=await source();
  await p.click('#agent');await click('Compare Plan!G5');
  await btn('Review 250').waitFor();
  assert.match(await work.locator('.aw-ranking').innerText(),/Earliest Plan!D8 · Jun 30, 2029 at Plan!G5 = 500/);
  await click('Add to recipe');
  assert.equal(await work.locator('.aw-checks li').count(),1);
  const comparison=await save('Save recipe');
  assert.deepEqual(comparison,recipe({tool:'sweep',args:{input:'Plan!G5',values:[0,100,250,500],watch:['Plan!D8','Plan!F8','Plan!H8']}}));
  const replay=await results();
  assert.equal(replay.steps[0].result.comparisons[0].minimum.result.display,'Jun 30, 2029');
  assert.equal(replay.steps[0].result.comparisons[1].maximum.result.display,'$2,910.85');
  assert.equal(await btn('Apply 1 input').count(),0);assert.equal(await source(),original);
  await shot('recipe-dates');await click('Edit recipe');
  for(const job of ['bad json','x'.repeat(65537),{format,steps:[],tools:['apply']},
    recipe({tool:'apply'}),recipe({tool:'preview_inputs'}),recipe({tool:'goal_seek'}),
    recipe({tool:'overview',args:{file:'/other.xlsx'}}),recipe({tool:'read_range',args:{range:'Plan!D8',refresh:true}}),
    recipe({tool:'overview'},{tool:'error_cells',args:{limit:9000}}),recipe(...Array(17).fill({tool:'overview'}))]){
    await load(job);await work.locator('.problem:not(:empty)').waitFor();
    assert.equal(await work.locator('.aw-checks li').count(),1);
    await click('Recipes');
  }
  await load(recipe({tool:'read_range',args:{range:'Missing!D8'}}));
  await work.getByText(/Missing!D8/).waitFor();await click('Run recipe');
  await work.locator('.problem:not(:empty)').waitFor();assert.match(await problem.innerText(),/Step 1/);
  assert.equal(await btn('Save results').count(),0);assert.equal(await source(),original);
  await press('Escape');
  await run(()=>loadBook(matineeWorkbook()));await go('Orders!C3');
  const matinee=await source();
  await p.click('#agent');await click('Recipes');
  assert.equal(await work.locator('.aw-checks li').count(),2);
  const boxOffice=JSON.parse(fs.readFileSync(require('node:path').resolve(__dirname,'../examples/Matinee-Analysis.khrecipe.json')));
  await click('Remove step 2 · Find errors');await click('Remove step 1 · Workbook overview');
  for(const step of boxOffice.steps){
    await field('Check to add').selectOption('summarize');
    assert.equal(await field('Table name or range').inputValue(),'BoxOffice');
    await field('Question for this step').fill(step.args.question);await click('Add step');
  }
  assert.deepEqual(await save('Save recipe'),boxOffice);
  const audience=await results();await shot('recipe-analysis');
  assert.deepEqual(audience.steps.map(({result:r})=>[r.items[0].label,r.items[0].value]),[['Circle',38],['Stalls',1050]]);
  await click('Edit recipe');
  await click('Remove step 2 · Analyze data');await click('Remove step 1 · Analyze data');
  await field('Check to add').selectOption('check_cells');
  await field('Range to check').fill('Orders!C3:E3');await click('Add step');
  const baseline=await save('Save recipe');
  assert.deepEqual(baseline,JSON.parse(fs.readFileSync(require('node:path').resolve(__dirname,'../examples/Matinee-Check.khrecipe.json'))));
  assert.match(await work.innerText(),/includes expected values/);
  const originalCheck=await results();assert.deepEqual(originalCheck.checks,{checked:3,passed:3,failed:0,ok:true});
  await click('Edit recipe');await field('Check to add').selectOption('audit_formulas');
  await field('Formula range').fill('E2:E23');await click('Add step');
  const checked=await results();
  assert.deepEqual(checked.checks,{checked:4,passed:4,failed:0,ok:true});
  assert.equal(checked.steps[1].result.matchingPairs,21);
  assert.match(await work.innerText(),/22 formulas · 0 possible exceptions/);
  await click('Edit recipe');await load(recipe({tool:'overview'},{tool:'error_cells'}));
  await btn('Remove step 2 · Find errors').waitFor();
  await field('Check to add').selectOption('column_profile');
  assert.equal(await field('Table name or range').inputValue(),'BoxOffice');
  await click('Add step');
  await field('Range or cell').fill('Orders!C3:E3');await click('Add step');
  await field('Check to add').selectOption('trace');await field('Formula cell').fill('E3');await click('Add step');
  await field('Check to add').selectOption('find_cells');await field('Text to find').fill('Gross');await click('Add step');
  await click('Remove step 1 · Workbook overview');
  const job=await save('Save recipe');
  assert.deepEqual(job.steps.map(s=>s.tool),['error_cells','column_profile','read_range','trace','find_cells']);
  assert.doesNotMatch(JSON.stringify(job),/2358|untrustedData|proposal/);
  await shot('recipe-builder');
  const receipt=await results();
  assert.deepEqual(receipt.steps[2].result.cells.map(v=>v.value),[2,24,48]);
  assert.equal(receipt.steps[1].result.columns[2].total,95);
  assert.equal(receipt.steps[1].result.columns[4].total,2358);
  assert.equal(receipt.steps[3].result.start.value,48);assert(receipt.steps[4].result.total>0);
  await shot('recipe-results');
  assert.equal(await source(),matinee);await press('Escape');
  await go('C3');await press('5');await press('Enter');
  const xlsx=await exportFile('Excel workbook (.xlsx)');
  await openFile('Weekly.xlsx',xlsx);await p.waitForFunction(()=>book.name==='Weekly');
  await go('Orders!C3');await p.click('#agent');await click('Recipes');
  await load(baseline);await btn('Remove step 1 · Check cell values').waitFor();
  const now=await results();
  assert.deepEqual(now.checks,{checked:3,passed:1,failed:2,ok:false});
  assert.deepEqual(now.steps[0].result.items.map(row=>[row.expected,row.actual.value,row.passed]),[
    [2,5,false],[24,24,true],[48,120,false]]);
  assert.equal(await work.locator('.aw-verdict').innerText(),'1 of 3 cell checks passed · 2 to review');
  await shot('recipe-changed');
  await click('Orders!E3');assert.equal(await p.inputValue('#address'),'E3');
  await go('C3');await p.click('#agent');await click('Recipes');
  await load(job);await btn('Remove step 5 · Find text').waitFor();
  await p.setViewportSize({width:375,height:800});await shot('recipe-mobile');
  assert(await work.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  const next=await results();
  assert.equal(next.steps[1].result.columns[2].total,98);
  assert.equal(next.steps[1].result.columns[4].total,2430);
  assert.deepEqual(next.steps[2].result.cells.map(v=>v.value),[5,24,120]);
  assert.equal(next.steps[3].result.start.value,120);
  await click('Edit recipe');
  await load(recipe({tool:'check_excel',args:{sheet:'Orders'}}));
  await btn('Remove step 1 · Check Excel results').waitFor();
  const excel=(await results()).steps[0].result;assert(excel.checked>0);assert.equal(excel.matched,excel.checked);
  await press('Escape');assert.deepEqual(requests,[]);
});
