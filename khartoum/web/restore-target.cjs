'use strict';
const fs=require('node:fs'),{join}=require('node:path');
require('./harness.cjs')('Reach a target · minimum edit search, fixed inputs, unchanged formulas, checks, Apply and Undo',
async({p,run,assert,go,menu,openFile,press})=>{
  const desk=p.locator('.agent-workbench[open]'),btn=name=>desk.getByRole('button',{name,exact:true});
  const click=name=>btn(name).click(),field=name=>desk.getByLabel(name,{exact:true});
  const shot=async name=>{if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:join(process.env.AUDIT_OUT,'target-'+name+'.png')})};
  const evidence=async(name,expected)=>{
    const saved=p.waitForEvent('download');await click('Excel evidence');
    const buffer=fs.readFileSync(await (await saved).path());
    if(process.env.AUDIT_OUT)fs.writeFileSync(join(process.env.AUDIT_OUT,name+'.xlsx'),buffer);
    const report=await run(source=>{
      const copy=fromExcel(fromBase64(source),'Evidence'),trial=revisionWorkbook(copy).calc;
      const read=(tab,row,col)=>trial.getCell(tab,row,col)?.text;
      return {sheets:copy.sheets.map(s=>s.name),row:[5,6,7,8,9,10].map(x=>read(0,6,x)),
        mismatches:[...trial.results[1].cells.values()].filter(v=>v.type===4&&v.text==='FALSE').length,
        errors:trial.results.reduce((n,r)=>n+[...r.cells.values()].filter(v=>v.type===16).length,0)};
    },buffer.toString('base64'));
    assert.deepEqual(report.sheets,['Target','Candidates','Contributions','Paths','Trials','Orders']);
    assert.deepEqual(report.row,expected);assert.equal(report.mismatches,0);assert.equal(report.errors,0);
    if(process.argv.includes('--write')&&name==='Encore-Target')fs.writeFileSync(join(__dirname,'../examples',name+'.xlsx'),buffer);
  };
  const example=name=>fs.readFileSync(join(__dirname,'../examples',name));
  const answer=desk.locator('.ch-answer');
  const search=async label=>{
    await click('Find fewest edits');
    await answer.filter({hasText:label}).waitFor({timeout:25000});
  };
  const snapshot=()=>run(()=>[serializeBook(),undo.length,model.lastCalculation]);
  const totals=()=>run(()=>[model.getCell(0,5,5).text,model.getCell(1,6,3).text,model.getCellContent(0,5,3)]);
  const network=[];
  p.on('request',r=>{if(/^https?:/.test(r.url()))network.push(r.resourceType())});
  const attach=async strict=>{
    await click('Use earlier Encore');
    const access=desk.getByRole('checkbox',{name:/Allow formula access/});
    assert(!await access.isChecked());
    if(strict){
      await field('Baseline workbook').setInputFiles(join(__dirname,'../examples/Encore-Earlier.xlsx'));
      await desk.getByRole('checkbox',{name:/Require matching saved results/}).check();
    }
    await access.check();
  };
  await openFile('Encore.xlsx',example('Encore.xlsx'));await p.waitForFunction(()=>book.name==='Encore');
  await go('Settlement!E5');
  const original=await snapshot(),first=await totals();
  await menu('Review','Ask Khartoum…');await field('Ask Khartoum').fill('Can we get E5 back to at least $1200?');await click('Ask');
  assert.match(await desk.innerText(),/earlier inputs could reach at least 1200/);
  await attach(true);await click('Explain change');
  await btn('Review 1 edit').waitFor({timeout:35000});
  assert.equal(await field('Target rule').inputValue(),'at_least');
  assert(await field('Target tolerance').isDisabled());
  assert.match(await answer.innerText(),/1,350\.00/);assert.match(await answer.innerText(),/3 of 8/);
  await shot('price');
  await evidence('Encore-Target',['8','3','6','1350','Matches','Proposed']);
  assert.deepEqual(await snapshot(),original);
  await field('Allow restoring Ticket price').uncheck();assert.equal(await btn('Review 1 edit').count(),0);
  await search('No match');assert.match(await answer.innerText(),/0 of 4/);
  await shot('pinned');await evidence('PinnedTarget',['4','0',undefined,undefined,'Matches','No match']);
  await field('Allow restoring Paid seats').uncheck();await field('Allow restoring Distributor rate').uncheck();
  await click('Find fewest edits');assert.match(await desk.locator('.problem').textContent(),/at least one/);
  for(const label of ['Ticket price','Paid seats','Distributor rate'])await field('Allow restoring '+label).check();
  await field('Target rule').selectOption('equal');await field('Maximum edits').selectOption('2');
  await search('No match');assert.match(await answer.innerText(),/0 of 7/);
  await field('Maximum edits').selectOption('3');await search('Proposed result');await btn('Review 3 edits').waitFor();
  assert.match(await answer.innerText(),/1,200\.00/);
  await field('Target result').fill('1153');await field('Target tolerance').fill('1');
  await search('1 of 8');assert.match(await answer.innerText(),/1,152\.00/);
  await field('Target tolerance').fill('-1');await click('Find fewest edits');
  assert.match(await desk.locator('.problem').textContent(),/tolerance/);
  await click('Use earlier result');await field('Target rule').selectOption('at_least');
  assert.equal(await field('Target result').inputValue(),'1200');
  // Cancellation in the same turn must leave no old result or edit.
  await run(()=>{
    const click=name=>document.querySelector('.agent-workbench button[aria-label="'+name+'"]').click();
    click('Find fewest edits');click('Stop');
  });
  await btn('Find fewest edits').waitFor();
  assert.equal(await answer.innerText(),'');
  await search('3 of 8');
  await p.setViewportSize({width:390,height:844});await shot('narrow');
  assert(await desk.locator('.aw-view').evaluate(e=>e.scrollWidth<=e.clientWidth+2));
  await click('Review 1 edit');assert(await btn('Apply 1 input').isDisabled());
  await click('Back');assert.equal(await field('Target rule').inputValue(),'at_least');
  assert.match(await answer.innerText(),/3 of 8/);
  await p.setViewportSize({width:1320,height:884});await click('Review 1 edit');await click('Run checks');
  assert.match(await desk.locator('.aw-plan-checks [role=status]').innerText(),/Proposed 4 of 4 passed/);
  assert.deepEqual(await snapshot(),original);await click('Apply 1 input');
  await desk.waitFor({state:'hidden'});assert.deepEqual(await totals(),['1350','15',first[2]]);
  await press('Control+z');assert.deepEqual(await totals(),first);
  await openFile('Encore-Minimum.xlsx',example('Encore-Minimum.xlsx'));await p.waitForFunction(()=>book.name==='Encore-Minimum');
  await go('Settlement!E5');const initial=await totals();
  await menu('Review','Explain a change…');await attach(true);
  await desk.getByRole('checkbox',{name:/Include one revised formula/}).check();
  await click('Explain change');await btn('Reach a target').waitFor({timeout:35000});await click('Reach a target');
  assert.equal(await desk.locator('.ch-choices input').count(),3);
  await search('No match');assert.match(await answer.innerText(),/0 of 8/);
  await field('Target rule').selectOption('at_least');await search('2 of 8');await shot('minimum');
  await evidence('MinimumTarget',['8','2','12','1350','Matches','Proposed']);
  await click('Review 1 edit');await click('Run checks');await click('Apply 1 input');await desk.waitFor({state:'hidden'});
  assert.deepEqual(await totals(),['1350','15',initial[2]]);
  assert.match(initial[2],/MAX/);
  await press('Control+z');assert.deepEqual(await totals(),initial);
  assert.deepEqual(network,[]);
},{offline:true});
