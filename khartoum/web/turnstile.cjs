'use strict';
const fs=require('node:fs'),{join,resolve}=require('node:path'),{pathToFileURL}=require('node:url');
const {spawnSync}=require('node:child_process');
require('./harness.cjs')('Turnstile offsets, duplicate references across venues, split deposits, evidence workbook and verified correction',
async({browser,p,run,press,assert,click,menu,exportFile,openFile})=>{
  const desk=p.locator('.agent-workbench[open]'),button=name=>desk.getByRole('button',{name,exact:true});
  const choose=name=>button(name).click(),field=name=>desk.getByLabel(name,{exact:true});
  const shot=async tag=>{if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:join(process.env.AUDIT_OUT,'turnstile-'+tag+'.png')})};
  const download=async action=>{
    const wait=p.waitForEvent('download');await choose(action);return fs.readFileSync(await (await wait).path());
  };
  const state=()=>run(()=>['B5','D5','F5','H5','D12','D15','H12','H15','J12','J15'].map(k=>valueAt(...position(k))));
  const original=['206','4459','0','192','14','22','-96','96','REVIEW','REVIEW'];
  const fixed=['206','4459','0','0','18','18','0','0','OK','OK'];
  await p.click('#file');await click('Example gallery…');
  const gallery=p.getByRole('dialog',{name:'Example gallery'});
  await gallery.getByRole('tab',{name:'Turnstile'}).click();
  await gallery.getByRole('button',{name:'Open example'}).click();await gallery.waitFor({state:'hidden'});
  await p.waitForFunction(()=>document.fonts.status==='loaded');
  assert.deepEqual(await state(),original);
  const initial=await run(()=>serializeBook());
  const pdf=await p.pdf({preferCSSPageSize:true,printBackground:true});
  const print=spawnSync('pdftotext',['-layout','-','-'],{input:pdf});
  if(print.status===0){
    const pages=print.stdout.toString().split('\f').filter(v=>v.trim());
    assert.equal(pages.length,1);
    for(const word of ['TURNSTILE','$4,459','$192','REVIEW','Arcade','Rialto'])assert(pages[0].includes(word),word);
  }
  await shot('original');
  const input=await exportFile('Excel workbook (.xlsx)');
  await menu('Review','Reconcile tables…');
  assert.equal(await field('Left source').inputValue(),'Bookings');
  assert.equal(await field('Right source').inputValue(),'Settled');
  await choose('Match columns');await choose('Add key');
  assert.equal(await field('Left key 1').inputValue(),'Receipt');assert.equal(await field('Right key 2').inputValue(),'Venue');
  await field('Compare amounts').check();assert.equal(await field('Left amount').inputValue(),'Gross');
  assert.equal(await field('Right amount').inputValue(),'Paid');
  await field('Round each amount').selectOption('2');await shot('columns');
  const metrics=()=>desk.locator('.rc-metrics b').allTextContents();
  await choose('Reconcile');assert.deepEqual(await metrics(),['7','3','1','21']);
  await choose('Group 3');
  assert.match(await desk.innerText(),/200.*Bank!E12/s);assert.match(await desk.innerText(),/184.*Bank!E17/s);
  await shot('split');await choose('Back to groups');
  await choose('Edit comparison');await field('Repeated keys').selectOption('group');await choose('Reconcile');
  assert.deepEqual(await metrics(),['8','2','1','21']);
  await shot('differences');
  await field('Include key values and amounts in exports').check();
  const report=await download('Excel report');
  await choose('Add to recipe');const recipe=JSON.parse(await download('Save recipe'));
  const spec=recipe.steps[0].args;
  assert.deepEqual(spec,{left:{table:'Bookings',keys:['Receipt','Venue'],amount:'Gross'},
    right:{table:'Settled',keys:['Receipt','Venue'],amount:'Paid'},duplicates:'group',text:'exact',tolerance:0,decimals:2});
  await choose('Run recipe');await button('Save results').waitFor();
  assert.match(await desk.innerText(),/8 of 10 checks passed/);
  await press('Escape');assert.equal(await run(()=>serializeBook()),initial);
  const check=()=>run(args=>{
    const s=agentSession();
    const status=s.call('reconcile_tables',{...args,showAmounts:true});
    return [status.ok,status.passed,status.items.map(v=>[v.address,v.delta])];
  },spec);
  assert.deepEqual(await check(),[false,8,[['Box!F12',-96],['Box!F15',96]]]);
  const proposal=await run(()=>{
    const a=agentSession({sheets:['Box'],tools:['read_range','preview_inputs']});
    const edits=[12,15].map(y=>({address:'Box!D'+y,value:a.call('read_range',{range:'Box!I'+y}).cells[0].value}));
    return a.call('preview_inputs',{edits,watch:['Box!D5','Box!F5','Box!H5','Box!H12','Box!H15']}).proposal;
  });
  const apply=async()=>{
    const prior=await run(()=>[serializeBook(),undo.length,JSON.stringify(book.sheets[1].rows)]);
    await menu('Review','Agent workbench…');await choose('Review proposal');
    await field('Proposal JSON').fill(JSON.stringify(proposal));await choose('Check proposal');
    assert.equal(await desk.locator('.problem').textContent(),'');
    await shot('review');assert.deepEqual(await state(),original);
    await desk.locator('input[type=file]').setInputFiles({name:'Turnstile.khrecipe.json',mimeType:'application/json',
      buffer:Buffer.from(JSON.stringify(recipe))});
    await button('Run checks').waitFor();assert(await button('Apply 2 inputs').isDisabled());
    await choose('Run checks');
    assert.match(await desk.locator('.aw-plan-checks [role=status]').textContent(),/Now 8 of 10.*Proposed 10 of 10/);
    const result=JSON.parse(await download('Save comparison'));
    assert.equal(result.before.failed,2);assert.equal(result.after.failed,0);
    await shot('proof');assert.deepEqual(await state(),original);
    await choose('Apply 2 inputs');await desk.waitFor({state:'hidden'});
    assert.deepEqual(await state(),fixed);
    assert.deepEqual(await check(),[true,10,[]]);
    assert.deepEqual(await run(()=>[undo.length,JSON.stringify(book.sheets[1].rows)]),[prior[1]+1,prior[2]]);
    return prior;
  };
  const prior=await apply();await shot('fixed');
  const reviewed=await exportFile('Excel workbook (.xlsx)');
  await press('Control+z');assert.equal(await run(()=>serializeBook()),prior[0]);
  await openFile('Turnstile.xlsx',input);await p.waitForFunction(()=>book.importKind==='xlsx');
  assert.deepEqual(await state(),original);
  await apply();
  await openFile('Turnstile-Reviewed.xlsx',reviewed);await p.waitForFunction(()=>book.name==='Turnstile-Reviewed');
  assert.deepEqual(await state(),fixed);assert.deepEqual(await check(),[true,10,[]]);
  const batch=await run(async({a,b,recipe})=>{
    const files=[new File([fromBase64(a)],'Turnstile.xlsx'),new File([fromBase64(b)],'Turnstile-Reviewed.xlsx')];
    const report=await agentRunFiles(files,recipe,true,new AbortController().signal,()=>{});
    return {report,bytes:toBase64(snapshotReportBytes(agentBatchWorkbook(report,true)))};
  },{a:input.toString('base64'),b:reviewed.toString('base64'),recipe});
  assert.deepEqual(batch.report.totals,{files:2,passed:1,review:1,observed:0,errors:0,verified:2,checked:20,failed:2});
  assert.equal(batch.report.files[0].steps[0].groups.difference,2);
  assert.doesNotMatch(JSON.stringify(batch.report),/Arcade|Rialto|4459|200|432/);
  for(const [file,content] of [['Turnstile.xlsx',input],['Turnstile-Reviewed.xlsx',reviewed],['Turnstile-Report.xlsx',report],
    ['Turnstile-Checks.xlsx',Buffer.from(batch.bytes,'base64')],['Turnstile.khartoum',initial+'\n'],
    ['Turnstile.khplan.json',JSON.stringify(proposal,null,2)+'\n'],['Turnstile.khrecipe.json',JSON.stringify(recipe,null,2)+'\n']]){
    if(process.env.AUDIT_OUT)fs.writeFileSync(join(process.env.AUDIT_OUT,file),content);
    if(process.argv.includes('--write'))fs.writeFileSync(resolve(__dirname,'../examples',file),content);
  }
  if(!process.argv.includes('--write'))return;
  const out=resolve(__dirname,'../../release');fs.mkdirSync(out,{recursive:true});
  fs.writeFileSync(join(out,'Khartoum-Turnstile.pdf'),pdf);
  const base=await run(async original=>{
    loadBook(decodeBook(JSON.parse(original)));
    return toBase64(new Uint8Array(await portableFile().arrayBuffer()));
  },initial);
  const target=join(out,'Khartoum-Turnstile.html');fs.writeFileSync(target,Buffer.from(base,'base64'));
  const page=await browser.newPage({offline:true});
  const errors=[];page.on('pageerror',e=>errors.push(e.message));
  page.on('request',r=>{if(/^https?:/i.test(r.url()))errors.push('network')});
  await page.goto(pathToFileURL(target).href,{timeout:60000});await page.waitForFunction(()=>window.khartoumReady);
  assert.deepEqual(await page.evaluate(args=>{
    const result=agentSession().call('reconcile_tables',args);
    return [valueAt(7,4),result.passed,result.failed];
  },spec),['192',8,2]);await page.close();
  assert.deepEqual(errors,[]);
},{offline:true});
