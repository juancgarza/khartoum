'use strict';
const fs=require('node:fs'),{join}=require('node:path');
require('./harness.cjs')('Range checks · moving map, cancellations, paged errors, cache safeguards and verified batch exports',
async({p,run,assert,menu,press,go,openFile})=>{
  const desk=p.locator('.agent-workbench[open]'),btn=name=>desk.getByRole('button',{name,exact:true}),click=name=>btn(name).click();
  const ready=()=>desk.locator('.wm-review').waitFor({timeout:30000});
  const permission=desk.getByRole('checkbox',{name:/Compare formulas and visible/});
  const choose=async(name,source)=>{
    const wait=p.waitForEvent('filechooser');await click(name);await (await wait).setFiles(source);
  };
  const sample=name=>join(__dirname,'../examples/',name);
  const file=(name,book)=>({name,mimeType:'application/octet-stream',buffer:Buffer.from(JSON.stringify(book))});
  const download=async name=>{
    const wait=p.waitForEvent('download');await click(name);return fs.readFileSync(await (await wait).path());
  };
  const shot=async tag=>{if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:join(process.env.AUDIT_OUT,'range-'+tag+'.png')})};
  const log=[];p.on('request',r=>{if(/^https?:/i.test(r.url()))log.push(r.resourceType())});
  await p.waitForFunction(()=>window.khartoumReady);
  const earlier=await run(()=>{
    const table=sheet('Receipts',[['Paid','Double','Status']]);
    for(let i=0;i<35;i++)table.rows.push([String(i+1),'=A'+(i+2)+'*2',i===0?'=1/0':'=1']);
    const source={name:'Earlier',index:0,sheets:[table]},later=structuredClone(source);
    for(const [i,row] of later.sheets[0].rows.entries())if(i)row[0]=String(i+10);
    Object.assign(later.sheets[0].rows[1],{2:'=1'});
    later.sheets[0].rows[35][2]='=NA()';
    later.name='Later';loadBook(later);
    return source;
  });
  await go('Receipts!A2:C36');
  const old=await run(()=>[serializeBook(),undo.length]);
  const attach=()=>choose('Choose baseline…',file('Before.khartoum',earlier));
  await menu('Review','Compare a range…');await attach();
  await desk.getByLabel('Comparison rule').selectOption('errors');await permission.check();
  await run(()=>{
    const original=calculateInWorker;
    window.rangePending=false;
    calculateInWorker=async(source,now,signal,name)=>{
      calculateInWorker=original;
      rangePending=true;
      try{await new Promise((_,reject)=>signal.addEventListener('abort',()=>reject(Error('aborted')),{once:true}))}
      finally{rangePending=false}
    };
  });
  await click('Compare range');await p.waitForFunction(()=>rangePending);
  await click('Stop');await p.waitForFunction(()=>!rangePending);
  assert(!await permission.isChecked());assert.equal(await desk.locator('.wm-review').count(),0);
  await permission.check();await click('Compare range');await ready();
  assert.match(await desk.innerText(),/104 of 105 cells without new errors/);
  assert.equal(await desk.locator('.wm-row[aria-pressed=true] code').innerText(),'C36');
  assert.match(await desk.locator('.wm-map').getAttribute('aria-label'),/C36/);
  await click('All (72)');await click('Next');
  assert.equal(await desk.locator('.wm-row[aria-pressed=true] code').innerText(),'B4');
  await click('Previous');assert.equal(await desk.locator('.wm-row[aria-pressed=true] code').innerText(),'A2');
  await click('Failed (1)');assert.equal(await desk.locator('.wm-row').count(),1);
  await click('Errors (2)');assert.equal(await desk.locator('.wm-row').count(),2);
  assert.match(await desk.innerText(),/Error cleared.*New error/s);await shot('errors');
  await click('Edit comparison');await permission.check();
  await choose('Choose baseline…',file('Hidden.khartoum',{...earlier,sheets:[{...earlier.sheets[0],hiddenRows:[16]}]}));
  assert(!await permission.isChecked());await permission.check();await click('Compare range');
  await desk.locator('.problem').filter({hasText:/visible/}).waitFor();
  assert.equal(await desk.locator('.wm-review').count(),0);await press('Escape');
  assert.deepEqual(await run(()=>[serializeBook(),undo.length]),old);
  await openFile('Encore.xlsx',fs.readFileSync(sample('Encore.xlsx')));await p.waitForFunction(()=>book.importKind==='xlsx');
  await go('Settlement!A5:E8');await menu('Review','Compare a range…');
  await choose('Choose baseline…',sample('Encore-Earlier.khartoum'));
  await permission.check();await desk.getByRole('checkbox',{name:/Require every formula/}).check();await click('Compare range');
  await desk.locator('.problem').filter({hasText:/exactly match/}).waitFor();
  assert.equal(await desk.locator('.wm-review').count(),0);
  await choose('Choose baseline…',sample('Encore-Earlier.xlsx'));await permission.check();
  await desk.getByRole('checkbox',{name:/Require every formula/}).check();await click('Compare range');await ready();
  assert.match(await desk.locator('.wm-cache').innerText(),/Earlier 6\/6 · Current 6\/6/);
  assert.equal(JSON.parse(await download('Save recipe')).steps[0].args.requireSaved,true);
  await click('Explain A5');assert(await desk.getByRole('checkbox',{name:/Require matching saved results/}).isChecked());
  await press('Escape');await menu('Review','Agent workbench…');await click('Recipes');
  await choose('Open recipe…',sample('Encore-Range.khrecipe.json'));await btn('Choose baseline…').waitFor();
  await choose('Choose baseline…',sample('Encore-Earlier.xlsx'));await click('Check files…');
  await choose('Choose workbooks…',['Encore.xlsx','Encore-Reviewed.xlsx','Encore-Minimum.xlsx'].map(sample));
  await desk.getByRole('checkbox',{name:/Allow formula access/}).check();await click('Run on files');
  await btn('Excel report').waitFor({timeout:60000});await shot('batch');
  const report=JSON.parse(await download('Save JSON'));
  assert.deepEqual(report.totals,{files:3,verified:3,observed:0,errors:0,passed:1,review:2,checked:135,failed:7});
  assert.equal(report.files[2].steps[3].rangeChanges.formulas,1);
  assert.doesNotMatch(JSON.stringify(report),/Inputs!|Settlement|Encore|1080|1200|ROUND|MAX/);
  const tabs=async raw=>run(buf=>fromExcel(fromBase64(buf),'Comparison').sheets.map(s=>s.name),raw.toString('base64'));
  const safe=await download('Excel report');assert.deepEqual(await tabs(safe),['Files','Steps','Ranges']);
  await desk.getByRole('checkbox',{name:/Include file names and addresses/}).check();
  const details=JSON.parse(await download('Save JSON'));
  assert.equal(details.files[2].steps[3].issues[0].address,'Settlement!C5');
  const marked=await download('Excel report');assert.deepEqual(await tabs(marked),['Files','Steps','Ranges','Issues']);
  if(process.env.AUDIT_OUT){
    fs.writeFileSync(join(process.env.AUDIT_OUT,'RangeBatch.xlsx'),marked);
    fs.writeFileSync(join(process.env.AUDIT_OUT,'RangeSafe.xlsx'),safe);
  }
  assert.deepEqual(log,[]);
},{offline:true});
