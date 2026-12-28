'use strict';
const fs=require('node:fs'),{join}=require('node:path');
require('./harness.cjs')('Nightfall · explain a late pickup, hold the deadline fixed, check the proposal and undo',
async({p,run,assert,menu,press,go,exportFile,openFile})=>{
  const web=[];p.on('request',r=>{if(/^https?:/.test(r.url()))web.push(r.url())});
  const desk=p.locator('.agent-workbench[open]'),btn=name=>desk.getByRole('button',{name,exact:true});
  const click=name=>btn(name).click({timeout:12000});
  const field=name=>desk.getByLabel(name,{exact:true});
  const shot=async tag=>{if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:join(process.env.AUDIT_OUT,'nightfall-'+tag+'.png')})};
  const save=async name=>{
    const wait=p.waitForEvent('download');await click(name);return fs.readFileSync(await (await wait).path());
  };
  const native=()=>run(()=>serializeBook());
  const schedule=()=>run(()=>[model.getCellContent(0,9,3),valueAt(2,9),valueAt(4,13),
    ...[1,3,5].map(col=>+model.getCell(0,5,col).text),model.getCellContent(0,5,5)]);
  await p.waitForFunction(()=>window.khartoumReady);
  await run(()=>loadBook(nightfallWorkbook(true)));const old=await native();
  const earlier=await exportFile('Excel workbook (.xlsx)');
  await run(()=>loadBook(nightfallWorkbook()));const start=await native();
  await go('Dispatch!E5');const initial=await schedule();
  assert.deepEqual(initial.slice(0,3),['5','9','3']);assert.equal(initial[5]-initial[4],.125);
  await shot('sheet');
  const current=await exportFile('Excel workbook (.xlsx)');
  await menu('Review','Explain a change…');await click('Use earlier Nightfall');
  const permit=desk.getByRole('checkbox',{name:/Allow formula access/});
  assert(!await permit.isChecked());assert(await desk.getByRole('checkbox',{name:/Test one formula/}).isChecked());
  assert(await desk.getByRole('checkbox',{name:/Include date/}).isChecked());
  await permit.check();await click('Explain change');await btn('Reach a target').waitFor({timeout:42000});
  assert.equal(await desk.locator('.ch-lead strong').innerText(),'+3d 03:00');
  assert.deepEqual(await desk.locator('.ch-formula code').allTextContents(),['=C8*2','Typed number']);
  assert.deepEqual(await desk.locator('.ch-row b').allTextContents(),['+2 days','+1 day','+03:00']);
  assert.match(await desk.locator('.ch-lead').innerText(),/2026-12-30 06:00 → 2027-01-02 09:00/);
  assert.match(await desk.locator('.ch-evidence').innerText(),/16 calculations/);
  const recipe=await save('Save recipe'),step=JSON.parse(recipe).steps[0];
  assert.deepEqual(step,{tool:'explain_change',args:{address:'Dispatch!E5',includeCalendar:true,includeReplacement:true,includeValues:true}});
  await shot('changes');
  await click('Reach a target');assert.equal(await field('Target result').inputValue(),'C5');
  assert.equal(await field('Target rule').inputValue(),'at_most');
  await click('Use earlier result');assert.equal(await field('Target result').inputValue(),'2026-12-30 06:00');
  await click('Find fewest edits');await desk.locator('.ch-answer').filter({hasText:'No match'}).waitFor({timeout:25000});
  await click('Use deadline');await click('Find fewest edits');await btn('Review 1 edit').waitFor({timeout:25000});
  assert.match(await desk.locator('.ch-answer').innerText(),/Fixed goal · Dispatch!C5 = 2027-01-02 06:00/);
  assert.match(await desk.locator('.ch-answer').innerText(),/Courier hour/);
  await shot('result');
  for(const width of [320,390,768,1190]){
    await p.setViewportSize({width,height:844});
    const overflow=await desk.evaluate(el=>[el,...el.querySelectorAll('form,.aw-view,.ch-lead,.ch-choices,.ch-fields,.ch-answer')]
      .filter(e=>e.scrollWidth>e.clientWidth+2).map(e=>e.className));
    assert.deepEqual(overflow,[],'layout at '+width);
    if(width===390)await shot('phone');
  }
  const evidence=await save('Excel evidence');
  assert.equal(await native(),start);await click('Review 1 edit');
  assert(await btn('Apply 1 input').isDisabled());
  await click('Run checks');await btn('Apply 1 input').waitFor();
  assert.match(await desk.locator('.aw-plan-checks [role=status]').innerText(),/Proposed 4 of 4 passed/);
  const checks=await save('Save checks'),plan=await save('Save proposal');
  const proposal=JSON.parse(plan);
  assert.deepEqual(proposal.edits,[{address:'Dispatch!C10',from:9,to:6}]);
  assert.deepEqual(proposal.watch.map(v=>v.address),['Dispatch!E5','Dispatch!C5']);
  assert.deepEqual(JSON.parse(checks).steps[0].args.checks.slice(-2),['E5','C5'].map(a=>({address:'Dispatch!'+a,expected:initial[4]})));
  await shot('checks');
  await click('Apply 1 input');await desk.waitFor({state:'hidden'});
  const result=await schedule();
  assert.deepEqual(result,['5','6','0',initial[3],initial[4],initial[4],initial[6]]);
  await shot('on-time');
  const reviewed=await exportFile('Excel workbook (.xlsx)');
  await press('Control+z');assert.deepEqual(await schedule(),initial);
  for(const [name,bytes,expected] of [['Nightfall',current,initial],['Nightfall-Reviewed',reviewed,result]]){
    await openFile(name+'.xlsx',bytes);await p.waitForFunction(name=>book.name===name,name);
    assert.deepEqual(await schedule(),expected);
    assert.deepEqual(await run(()=>choicesFor(validationAt(2,9))),['6','9']);
    const clean=await run(()=>agentSession().call('check_excel',{requireMatch:true}));
    assert(clean.ok);assert.equal(clean.checked,7);
  }
  await openFile('Nightfall-Evidence.xlsx',evidence);await p.waitForFunction(()=>book.name==='Nightfall-Evidence');
  const proof=await run(()=>[model.getCell(0,6,9).text,model.getCell(0,6,8).text,
    model.results.some(r=>[...r.cells.values()].some(v=>v.type===16)),serializeBook().includes('=C8*2')]);
  assert.deepEqual(proof,['Matches',String(initial[4]),false,false]);
  for(const [name,bytes] of [['Nightfall-Earlier.khartoum',old+'\n'],['Nightfall.khartoum',start+'\n'],
    ['Nightfall-Earlier.xlsx',earlier],['Nightfall.xlsx',current],['Nightfall-Reviewed.xlsx',reviewed],['Nightfall-Evidence.xlsx',evidence],
    ['Nightfall.khrecipe.json',recipe],['Nightfall.khplan.json',plan],['Nightfall-Checks.khrecipe.json',checks]]){
    if(process.env.AUDIT_OUT)fs.writeFileSync(join(process.env.AUDIT_OUT,name),bytes);
    if(process.argv.includes('--write'))fs.writeFileSync(join(__dirname,'../examples',name),bytes);
  }
  assert.deepEqual(web,[]);
},{offline:true});
