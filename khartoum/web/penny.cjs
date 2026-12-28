'use strict';
const fs=require('node:fs'),{join,resolve}=require('node:path');
const {spawnSync}=require('node:child_process');
require('./harness.cjs')('Penny · preserved precision, projected totals, signed check, undo, reopen and private batch receipt',
async({p,run,press,assert,click,menu,exportFile,openFile,go})=>{
  const desk=p.locator('.agent-workbench[open]'),button=name=>desk.getByRole('button',{name,exact:true});
  const choose=name=>button(name).click({timeout:4500}),field=name=>desk.getByLabel(name,{exact:true});
  const shot=async tag=>{if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:join(process.env.AUDIT_OUT,'penny-'+tag+'.png')})};
  const download=async action=>{
    const wait=p.waitForEvent('download');await choose(action);return JSON.parse(fs.readFileSync(await (await wait).path()));
  };
  const state=()=>run(()=>['B5','D5','E12','H5','I5','I9','I10','I11','I12'].map(s=>valueAt(...position(s))));
  const start=['2.49','2.48','2.475','2.49','0.01','0.825','Pending','0.01','REVIEW'];
  const end=[...start.slice(0,6),'2.49','0','MATCH'];
  await p.click('#file');await click('Example gallery…');
  const gallery=p.getByRole('dialog',{name:'Example gallery'});
  await gallery.getByRole('tab',{name:'Penny'}).click();
  await gallery.getByRole('button',{name:'Open example'}).click();await gallery.waitFor({state:'hidden'});
  await p.waitForFunction(()=>document.fonts.status==='loaded');
  assert.deepEqual(await state(),start);
  const initial=await run(()=>serializeBook());
  const pdf=await p.pdf({preferCSSPageSize:true,printBackground:true});
  const print=spawnSync('pdftotext',['-layout','-','-'],{input:pdf});
  if(print.status===0){
    const pages=print.stdout.toString().split('\f').filter(v=>v.trim());
    assert.equal(pages.length,1);
    for(const word of ['PENNY','$2.48','$2.49','$0.01','REVIEW','$0.825'])assert(pages[0].includes(word),word);
  }
  await shot('sheet');
  const input=await exportFile('Excel workbook (.xlsx)');
  const open=async()=>{
    await go('E9:E11');await menu('Review','Check rounding…');
    assert.equal(await field('Source').inputValue(),'Charges');
    assert.equal(await field('Amount field').inputValue(),'Fee');
    assert.match(await desk.innerText(),/Rounding each line gives 0\.01 more/);
    await field('Recorded total').fill('H5');await choose('Compare totals');
    assert.deepEqual(await desk.locator('.rn-amounts strong').allTextContents(),['2.49','2.48','2.49']);
    assert.equal(await desk.locator('.rn-match strong').textContent(),'2.49');
    assert.equal(await desk.locator('.rn-results tbody tr').count(),3);
    assert.match(await desk.innerText(),/0\.825\s+0\.83/);
  };
  await open();await shot('check');
  await field('Required match').selectOption('lines');await choose('Compare totals');
  assert.equal(await desk.locator('.rn-heading span').textContent(),'Passed');
  await field('Required match').selectOption('both');await choose('Compare totals');
  const check=await download('Save check');
  assert.deepEqual(check.steps,[{tool:'check_rounding',args:{table:'Charges',field:'Fee',places:2,target:'Tickets!H5',basis:'both'}}]);
  await choose('Add to recipe');await choose('Run recipe');await button('Save results').waitFor();
  assert.match(await desk.innerText(),/0 of 1 checks passed/);
  assert.match(await desk.innerText(),/Only rounding each line matches/);
  await press('Escape');assert.equal(await run(()=>serializeBook()),initial);
  await open();
  const apply=async()=>{
    await choose('Preview rounded column');
    assert.equal(await desk.locator('.problem').textContent(),'');
    assert.match(await desk.innerText(),/Tickets!F9\s+0\.825\s+\$0\.83/);
    assert(await button('Apply 1 column').isDisabled());
    const recipe=await download('Save checks'),plan=await download('Save proposal');
    assert.equal(plan.formula,'=ROUND([@Fee],2)');assert.equal(recipe.steps.length,2);
    await choose('Run checks');
    assert.equal(await desk.locator('.problem').textContent(),'');
    assert.match(await desk.locator('.aw-plan-checks [role=status]').textContent(),/Now 0 of 2.*Proposed 2 of 2 passed/);
    const receipt=await download('Save comparison');
    assert.equal(receipt.before.failed,2);assert.equal(receipt.after.failed,0);
    assert.doesNotMatch(JSON.stringify(receipt),/Ticket|2\.49|0\.825|H5|Billed|Charges/);
    await shot('proposal');assert.deepEqual(await state(),start);
    await choose('Apply 1 column');await desk.waitFor({state:'hidden'});
    assert.deepEqual(await state(),end);
    return {plan,recipe};
  };
  const {plan,recipe}=await apply();await shot('after');
  const reviewed=await exportFile('Excel workbook (.xlsx)');
  await press('Control+z');assert.equal(await run(()=>serializeBook()),initial);
  await openFile('Penny.xlsx',input);await p.waitForFunction(()=>book.importKind==='xlsx');
  assert.deepEqual(await state(),start);await open();
  const replay=await apply();assert.deepEqual(replay,{plan,recipe});
  await openFile('Penny-Reviewed.xlsx',reviewed);await p.waitForFunction(()=>book.name==='Penny-Reviewed');
  assert.deepEqual(await state(),end);
  assert.deepEqual(await run(job=>job.steps.map(({tool,args})=>agentSession().call(tool,args).ok),recipe),[true,true]);
  const batch=await run(async({a,b,job})=>{
    const files=[new File([fromBase64(a)],'Penny.xlsx'),new File([fromBase64(b)],'Penny-Reviewed.xlsx')];
    const report=await agentRunFiles(files,job,true,new AbortController().signal,()=>{});
    const summary=agentBatchExport(report,false),workbook=agentBatchWorkbook(report,false);
    return {summary,tabs:workbook.sheets.map(s=>s.name),bytes:toBase64(snapshotReportBytes(workbook))};
  },{a:input.toString('base64'),b:reviewed.toString('base64'),job:check});
  assert.equal(batch.summary.totals.verified,2);
  assert.equal(batch.summary.files[0].steps[0].matches,'lines');
  assert.doesNotMatch(JSON.stringify(batch.summary),/Ticket|2\.49|0\.825|H5|Billed|Charges/);
  assert(batch.tabs.includes('Rounding'));
  const json=o=>JSON.stringify(o,null,2)+'\n';
  for(const [file,content] of [['Penny.xlsx',input],['Penny-Reviewed.xlsx',reviewed],['Penny.khartoum',initial+'\n'],
    ['Penny-Checks.xlsx',Buffer.from(batch.bytes,'base64')],['Penny-Check.khrecipe.json',json(check)],
    ['Penny.khrecipe.json',json(recipe)],['Penny.khplan.json',json(plan)]]){
    if(process.env.AUDIT_OUT)fs.writeFileSync(join(process.env.AUDIT_OUT,file),content);
    if(process.argv.includes('--write'))fs.writeFileSync(resolve(__dirname,'../examples',file),content);
  }
  if(process.env.AUDIT_OUT)fs.writeFileSync(join(process.env.AUDIT_OUT,'Penny.pdf'),pdf);
  if(process.argv.includes('--write')){
    const out=resolve(__dirname,'../../release');fs.mkdirSync(out,{recursive:true});
    fs.writeFileSync(join(out,'Khartoum-Penny.pdf'),pdf);
  }
},{offline:true});
