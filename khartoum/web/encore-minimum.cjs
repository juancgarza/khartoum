'use strict';
const fs=require('node:fs'),{join,resolve}=require('node:path');
require('./harness.cjs')('Encore minimum · 16 paired calculations, private formula labels, verified numeric restore and reversal',
async({p,run,press,assert,menu,exportFile,openFile,go})=>{
  const desk=p.locator('.agent-workbench[open]'),btn=name=>desk.getByRole('button',{name,exact:true});
  const click=name=>btn(name).click({timeout:6000});
  const shot=async tag=>{if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:join(process.env.AUDIT_OUT,'minimum-'+tag+'.png')})};
  const download=async name=>{
    const wait=p.waitForEvent('download');await click(name);return fs.readFileSync(await (await wait).path());
  };
  const then='=ROUND(A5*E8,2)',now='=MAX(400,ROUND(A5*E8,2))';
  await p.waitForFunction(()=>window.khartoumReady);
  await run(()=>loadBook(encoreWorkbook(false,true)));
  const initial=await exportFile('Excel workbook (.xlsx)');
  await openFile('Encore-Minimum.xlsx',initial);await p.waitForFunction(()=>book.importKind==='xlsx');
  await go('Settlement!E5');await shot('source');
  const state=()=>run(()=>[valueAt(2,4),valueAt(4,4),model.getCellContent(0,5,3),model.getCell(1,6,3).text,undo.length]);
  const baseline=await state();
  assert.deepEqual(baseline.slice(0,4),['400','1040',now,'12']);
  await menu('Review','Explain a change…');await click('Use earlier Encore');
  const permit=desk.getByRole('checkbox',{name:/Allow formula access/});
  await permit.check();await click('Explain change');
  await desk.getByText(/A formula changed/i).waitFor({timeout:30000});
  assert.equal(await desk.locator('.ch-results').count(),0);
  await desk.getByLabel('Baseline workbook').setInputFiles(resolve(__dirname,'../examples/Encore-Earlier.xlsx'));
  await permit.check();
  await desk.getByRole('checkbox',{name:/Include one revised/}).check();
  await click('Explain change');await btn('Distributor fee').waitFor({timeout:40000});
  assert.equal(await desk.locator('.ch-lead strong').textContent(),'−$160.00');
  assert.match(await desk.innerText(),/16 of 16 matched/);
  assert.match(await desk.locator('.ch-evidence').textContent(),/Both saved results match/);
  await click('Distributor fee');
  const precision=desk.getByRole('checkbox',{name:'Full precision',exact:true});
  assert.match(await desk.locator('.ch-scale').innerText(),/Rounded contributions differ by 1 cent/);
  const share=desk.locator('.ch-row[aria-pressed=true] b');
  assert.equal(await share.innerText(),'−$71.42');
  await precision.check();
  assert.equal(Number((await share.innerText()).replace('−','-')),-857/12);
  for(const width of [360,385,748,1200]){
    await p.setViewportSize({width,height:864});
    assert(await desk.evaluate(el=>['.aw-view','.ch-rows','.ch-scale','.ch-why'].every(q=>{
      const node=el.querySelector(q);return node.scrollWidth<=node.clientWidth+1;
    })),String(width));
    if(width===360)await shot('small');
  }
  await precision.uncheck();
  assert.equal(await share.innerText(),'−$71.42');
  assert.deepEqual(await desk.locator('.ch-formula code').allTextContents(),[then,now]);
  assert.equal(await desk.locator('.ch-restore b').textContent(),'$1,080.00');
  assert.equal(await btn('Review restoring Distributor fee').count(),0);
  assert.match(await btn('Distributor fee').innerText(),/−\$71\.42/);await shot('formula');
  const recipe=JSON.parse(await download('Save recipe')),evidence=await download('Excel report');
  assert.deepEqual(recipe.steps,[{tool:'explain_change',args:{address:'Settlement!E5',includeValues:true,includeFormula:true}}]);
  assert.doesNotMatch(JSON.stringify(recipe),/MAX|ROUND|Minimum|400|1200/);
  await click('All combinations (16)');
  assert.equal(await btn('Review restoring all inputs').count(),0);
  assert.equal(await desk.locator('.ch-body tbody button').count(),7);
  assert.equal(await desk.locator('.ch-body tbody tr').count(),16);
  const bad=await run(()=>{
    const reference=revisionWorkbook(encoreWorkbook(true));
    const result=agentSession({formulas:true},reference).call('explain_change',{address:'Settlement!E5',includeFormula:true,includeValues:true});
    const j=result.items.findIndex(e=>e.currentType==='formula');
    const invalid=result.trials.filter(t=>!(t.mask&(1<<j)));
    let rejected=0;
    for(const {mask} of invalid)try{changeRestore(result,mask)}catch{rejected++}
    return rejected;
  });
  assert.equal(bad,8);
  await click('Contributions');await click('Ticket price');await click('Review restoring Ticket price');
  const plan=JSON.parse(await download('Save proposal'));
  assert.deepEqual(plan.edits,[{address:'Inputs!C6',from:12,to:15}]);
  assert.doesNotMatch(JSON.stringify(plan),/MAX|ROUND/);
  await click('Run checks');assert.match(await desk.innerText(),/Proposed 4 of 4 passed/);
  await click('Apply 1 input');await desk.waitFor({state:'detached'});
  assert.deepEqual((await state()).slice(0,4),['450','1350',now,'15']);
  await press('Control+z');assert.deepEqual(await state(),baseline);
  await openFile('Minimum evidence.xlsx',evidence);await p.waitForFunction(()=>book.name==='Minimum evidence');
  const review=await run(()=>({
    valid:!model.results.some(r=>[...r.cells.values()].some(c=>c.type===16)),
    leak:serializeBook().includes('MAX(400')||serializeBook().includes('ROUND(A5'),
    source:book.sheets[0].rows[5].slice(0,3),
    residual:[4,5].map(col=>+model.getCell(0,13,col).text),
    rows:model.results[3].rows.size,
    change:[4,5].map(col=>+model.getCell(0,6,col).text)
  }));
  assert(review.valid&&!review.leak);assert.equal(review.rows,29);
  assert.deepEqual(review.source,['Settlement!C5','Earlier formula','Current formula']);
  for(const n of review.residual)assert(Math.abs(n)<1e-10);
  for(const n of review.change)assert(Math.abs(n+857/12)<1e-10);
  for(const [name,content] of [['Encore-Minimum.xlsx',initial],['Encore-Minimum.khrecipe.json',JSON.stringify(recipe,null,2)+'\n'],
    ['Encore-Minimum-Evidence.xlsx',evidence]]){
    if(process.env.AUDIT_OUT)fs.writeFileSync(join(process.env.AUDIT_OUT,name),content);
    if(process.argv.includes('--write'))fs.writeFileSync(resolve(__dirname,'../examples',name),content);
  }
},{offline:true});
