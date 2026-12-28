'use strict';
const fs=require('node:fs'),{resolve,join}=require('node:path'),{pathToFileURL}=require('node:url');
const {spawnSync}=require('node:child_process');
require('./harness.cjs')('Continuity ticket reconciliation, repeatable scan and reviewed formula repairs',
async({browser,p,run,assert,press,click,go,menu,exportFile,openFile})=>{
  await p.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
  const shot=async name=>{if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:process.env.AUDIT_OUT+'/continuity-'+name+'.png'})};
  const cells=ids=>run(list=>list.map(id=>valueAt(...position(id))),ids.split(' '));
  const check=async repaired=>{
    assert.deepEqual(await cells('B5 D5 F5 J5 J19 J20'),repaired?
      ['240','5290','0','4232','24 of 24 formulas','BALANCED']:
      ['240','4930','360','4040','22 of 24 formulas','REVIEW NEEDED']);
    const problems=await run(()=>[...model.results[0].cells.values()].filter(c=>c.type===16).map(c=>c.text));
    assert.deepEqual(problems,[]);
  };
  await p.click('#file');await click('Example gallery…');
  const gallery=p.getByRole('dialog',{name:'Example gallery'});
  await gallery.getByRole('tab',{name:'Continuity'}).click();await shot('preview');
  await gallery.getByRole('button',{name:'Open example'}).click();await gallery.waitFor({state:'hidden'});
  await shot('start');assert.equal(await p.locator('#address').inputValue(),'D9:G20');
  await check(false);
  const initial=await run(()=>serializeBook());
  const pdf=await p.pdf({preferCSSPageSize:true,printBackground:true});
  const printed=spawnSync('pdftotext',['-layout','-','-'],{input:pdf});
  if(printed.status===0){
    const pages=printed.stdout.toString().split('\f').filter(t=>t.trim());
    assert.equal(pages.length,1);assert.match(pages[0],/REVIEW NEEDED/);
    for(const expected of ['CONTINUITY','$360','$4,930','$4,040','22 of 24 formulas'])assert(pages[0].includes(expected),expected);
  }
  const xlsx=await exportFile('Excel workbook (.xlsx)');
  const work=p.locator('.agent-workbench[open]');
  const button=name=>work.getByRole('button',{name,exact:true});
  const choose=name=>button(name).click();
  const execute=async()=>{
    await menu('Review','Check formula patterns…');
    assert.equal(await work.locator('.problem').textContent(),'');
    assert.equal(await work.getByLabel('Scan range').inputValue(),'Shows!D9:G20');
    assert.equal(await work.getByLabel('Watch results').inputValue(),'Shows!D5, Shows!F5, Shows!J5');
    assert.equal(await work.locator('.aw-scan input[type=checkbox]').count(),3);
    for(const cell of ['F11','F15','G18'])await work.getByLabel('Select Shows!'+cell,{exact:true}).check();
    await shot('scan');await choose('Review selected');
    assert.equal(await work.locator('.problem').textContent(),'');
    await shot('review');
    assert.match(await work.getByRole('table',{name:'Formula repairs'}).innerText(),/Same result/);
    await check(false);
    const download=p.waitForEvent('download');await choose('Save proposal');
    const plan=JSON.parse(fs.readFileSync(await (await download).path(),'utf8'));
    assert.deepEqual(plan.edits.map(e=>e.kind),['missing','constant','inconsistent']);
    assert.deepEqual(plan.edits.map(e=>e.to),['=D11*E11','=D15*E15','=ROUND(F18*(1-$J$9),2)']);
    assert.deepEqual(plan.watch.map(w=>[w.from.value,w.to.value]),[[4930,5290],[360,0],[4040,4232]]);
    await choose('Apply 3 formulas');await work.waitFor({state:'hidden'});
    await check(true);return plan;
  };
  const plan=await execute();
  const repaired=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT){
    fs.writeFileSync(join(process.env.AUDIT_OUT,'Continuity.xlsx'),xlsx);
    fs.writeFileSync(join(process.env.AUDIT_OUT,'ContinuityFixed.xlsx'),repaired);
  }
  await go('D15');await p.keyboard.type('30');await press('Enter');
  assert.deepEqual(await cells('D5 F5 J5 F15 G15 J20'),['5410','-120','4328','720','576','REVIEW NEEDED']);
  await press('Control+z');await check(true);await press('Control+z');await check(false);
  await openFile('Continuity.xlsx',xlsx);
  await p.waitForFunction(()=>book.name==='Continuity'&&book.importKind==='xlsx');
  await check(false);await go('D9:G20');
  assert.deepEqual(await execute(),plan);
  const recipe={format:'khartoum.recipe/v1',steps:[
    {tool:'audit_formulas',args:{range:'Shows!D9:G20'}},
    {tool:'check_cells',args:{checks:[{address:'Shows!F5',expected:0},{address:'Shows!J20',expected:'BALANCED'}]}}
  ]};
  await openFile('Fixed.xlsx',repaired);await p.waitForFunction(()=>book.name==='Fixed');
  await check(true);
  assert.equal(await run(()=>agentSession().call('audit_formulas',{range:'Shows!D9:G20'}).total),0);
  await go('F5');await shot('balanced');
  const ruleFile=resolve(__dirname,'../examples/Continuity-Rules.khrecipe.json');
  const job=JSON.parse(fs.readFileSync(ruleFile));
  const comparison=await run(async({job,first,last})=>{
    const files=[new File([fromBase64(first)],'Continuity.xlsx'),new File([fromBase64(last)],'Continuity-Reviewed.xlsx')];
    const report=await agentRunFiles(files,job,true,new AbortController().signal,()=>{});
    return {report,bytes:toBase64(snapshotReportBytes(agentBatchWorkbook(report,true)))};
  },{job,first:xlsx.toString('base64'),last:repaired.toString('base64')});
  assert.deepEqual(comparison.report.totals,{files:2,passed:1,review:1,observed:0,errors:0,verified:2,checked:12,failed:4});
  const report=Buffer.from(comparison.bytes,'base64');
  if(process.env.AUDIT_OUT)fs.writeFileSync(join(process.env.AUDIT_OUT,'ContinuityReport.xlsx'),report);
  await check(true);
  if(!process.argv.includes('--write'))return;
  const out=resolve(__dirname,'../examples'),release=resolve(__dirname,'../../release');
  for(const dir of [out,release])fs.mkdirSync(dir,{recursive:true});
  fs.writeFileSync(join(out,'Continuity.khartoum'),initial+'\n');
  fs.writeFileSync(join(out,'Continuity.xlsx'),xlsx);
  fs.writeFileSync(join(out,'Continuity-Reviewed.xlsx'),repaired);
  fs.writeFileSync(join(out,'Continuity-Report.xlsx'),report);
  for(const [suffix,data] of [['khrecipe',recipe],['khplan',plan]])
    fs.writeFileSync(join(out,'Continuity.'+suffix+'.json'),JSON.stringify(data,null,2)+'\n');
  fs.writeFileSync(join(release,'Khartoum-Continuity.pdf'),pdf);
  const data=await run(async text=>{
    loadBook(decodeBook(JSON.parse(text)));
    return toBase64(new Uint8Array(await portableFile().arrayBuffer()));
  },initial);
  const target=join(release,'Khartoum-Continuity.html');
  fs.writeFileSync(target,Buffer.from(data,'base64'));
  const page=await browser.newPage({offline:true,viewport:{width:1180,height:865}});
  const errors=[];
  page.on('pageerror',e=>errors.push(e.message));
  page.on('request',r=>{if(/^https?:/i.test(r.url()))errors.push('Network request')});
  await page.goto(pathToFileURL(target).href,{timeout:60000});
  await page.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
  assert.equal(await page.evaluate(()=>valueAt(5,4)),'360');
  await page.evaluate(()=>agentWorkbench('patterns'));
  assert.equal(await page.locator('.aw-scan input[type=checkbox]').count(),3);
  await page.close();assert.deepEqual(errors,[]);
},{offline:true});
