'use strict';
const fs=require('node:fs'),{resolve}=require('node:path');
require('./harness.cjs')('File batches, canceled workers, verified replay and privacy of JSON and Excel reports',
async({p,run,assert,press,menu,openFile})=>{
  const work=p.locator('.agent-workbench[open]'),btn=name=>work.getByRole('button',{name,exact:true});
  const click=name=>btn(name).click(),field=name=>work.getByLabel(name,{exact:true});
  const local=name=>fs.readFileSync(resolve(__dirname,'../examples',name));
  const file=(name,buffer)=>({name,buffer,mimeType:'application/octet-stream'});
  const shot=async name=>{if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:process.env.AUDIT_OUT+'/batch-'+name+'.png'})};
  const download=async action=>{
    const pending=p.waitForEvent('download');await click(action);
    const item=await pending;return fs.readFileSync(await item.path());
  };
  const recipe='Continuity-Rules.khrecipe.json';
  const job=JSON.parse(local(recipe)),original=JSON.parse(local('Continuity.khartoum'));
  const changed=structuredClone(original);
  for(const edit of JSON.parse(local('Continuity.khplan.json')).edits){
    const [,col,row]=edit.address.match(/!([A-Z])(\d+)/);
    changed.sheets[0].rows[+row-1][col.charCodeAt(0)-65]=edit.to;
  }
  const inputs=[file('Week 1.xlsx',local('Continuity.xlsx')),file('Week 2.khartoum',Buffer.from(JSON.stringify(changed))),
    file('==PRIVATE.xlsx',local('Continuity.xlsx')),file('Unreadable.khartoum',Buffer.from('secrets'))];
  const traffic=[];
  p.on('request',r=>{if(/^https?:/.test(r.url()))traffic.push(r.resourceType())});
  await run(()=>{
    const Native=window.Worker,created=new Set(),stopped=new Set();
    window.Worker=class extends Native{
      constructor(...params){super(...params);created.add(this)}
      terminate(){stopped.add(this);super.terminate()}
    };
    window.readerLifecycle=()=>[created.size,stopped.size];
  });
  const pick=async files=>work.locator('input[type=file]').setInputFiles(files);
  const start=async()=>{
    await menu('Review','Agent workbench…');await click('Recipes');
    await pick(file(recipe,local(recipe)));
    await btn('Remove step 1 · Check table').waitFor();await click('Check files…');
    assert(await btn('Run on files').isDisabled());
  };
  const snapshot=()=>run(()=>[serializeBook(),undo.length,redo.length,model.lastCalculation]);
  await run(()=>loadBook(matineeWorkbook()));
  const before=await snapshot();
  await start();
  await pick(inputs);await pick(file('Extra.xlsx',Buffer.alloc(0)));
  assert.equal(await work.locator('.aw-file-list li').count(),5);
  await click('Remove file 5');
  assert.equal(await work.locator('.aw-file-list li').count(),4);
  assert(await work.getByRole('checkbox',{name:/Verify by repeating/}).isChecked());
  await shot('picker');
  // Stop in the same turn as starting to avoid races on fast machines.
  await run(()=>{
    const root=document.querySelector('.agent-workbench');
    root.querySelector('button[aria-label="Run on files"]').click();
    root.querySelector('button[aria-label="Stop"]').click();
  });
  await btn('Run on files').waitFor();
  assert(!await btn('Excel report').count());assert.deepEqual(await snapshot(),before);
  await click('Run on files');await btn('Excel report').waitFor({timeout:60000});
  await shot('results');
  const table=work.getByRole('table',{name:'Workbook results'});
  assert.deepEqual(await table.locator('tr td:nth-child(3)').allTextContents(),['Review','Passed','Review','Error']);
  assert.deepEqual(await table.locator('tr td:nth-child(4)').allTextContents(),['2 of 6','6 of 6','2 of 6','—']);
  assert.match(await work.locator('.aw-file-detail').innerText(),/Shows!G18/);
  assert.match(await work.innerText(),/10 of 18 checks passed.*3 of 4 files returned identical results twice/);
  await click('Inspect file 4 · Unreadable.khartoum');
  assert.match(await work.locator('.aw-file-detail').innerText(),/Could not read this workbook/);
  assert.doesNotMatch(await work.innerText(),/secrets/);
  await click('Inspect file 2 · Week 2.khartoum');
  assert.match(await work.locator('.aw-file-detail').innerText(),/0 of 12 rows affected/);
  const redacted=await download('Save JSON');
  assert.doesNotMatch(redacted.toString(),/Week|PRIVATE|Unreadable|\.xlsx|Shows!|600|secrets|G18/);
  const totals={files:4,passed:1,review:2,observed:0,errors:1,verified:3,checked:18,failed:8};
  assert.deepEqual(JSON.parse(redacted).totals,totals);
  const safe=await download('Excel report');
  await field('Include file names and addresses in exports').check();
  const report=JSON.parse(await download('Save JSON'));
  assert.deepEqual(report.totals,totals);
  assert.equal(report.files[2].name,'==PRIVATE.xlsx');
  assert.equal(report.files[0].steps[0].issues[1].address,'Shows!F15');
  assert.doesNotMatch(JSON.stringify(report),/600|D11\*E11|secrets/);
  const detailed=await download('Excel report');
  if(process.env.AUDIT_OUT){
    fs.writeFileSync(process.env.AUDIT_OUT+'/BatchReport.xlsx',detailed);
    fs.writeFileSync(process.env.AUDIT_OUT+'/BatchSafe.xlsx',safe);
    fs.writeFileSync(process.env.AUDIT_OUT+'/BatchReport.json',JSON.stringify(report));
  }
  assert.deepEqual(await snapshot(),before);
  await p.setViewportSize({width:390,height:844});await shot('narrow');
  assert(await work.evaluate(e=>e.scrollWidth<=e.clientWidth+2));
  assert(await work.locator('.aw-view').evaluate(e=>e.scrollWidth<=e.clientWidth+2));
  await p.setViewportSize({width:1320,height:884});
  await click('Choose files');
  await work.getByRole('checkbox',{name:/Verify by repeating/}).uncheck();
  await click('Remove file 4');await click('Remove file 3');await click('Remove file 1');
  await click('Run on files');await btn('Excel report').waitFor();assert.match(await work.innerText(),/Verification was off/);
  assert.equal(JSON.parse(await download('Save JSON')).totals.verified,0);
  await press('Escape');assert.deepEqual(await snapshot(),before);
  const activeCheck=await run(async job=>{
    const blob=agentBatchURL(),control=new AbortController();
    try{
      const file=new File(['{}'],'Bad.xlsx');
      const failed=await agentReadFile(blob,file,job,{index:1,now:44257},control.signal,0);
      const aborted=agentReadFile(blob,file,job,{index:2,now:44257},control.signal);
      control.abort();
      try{await aborted;return false}catch(e){return [failed.reason,e.name]}
    }finally{URL.revokeObjectURL(blob)}
  },job);
  assert.deepEqual(activeCheck,['timeout','AbortError']);
  assert.deepEqual(await run(()=>readerLifecycle()),[8,8]);
  await openFile('Hidden names.xlsx',safe);
  await p.waitForFunction(()=>book.name==='Hidden names');
  const check=()=>run(()=>({tabs:book.sheets.map(s=>s.name),
    formulas:model.inputs.flatMap(m=>Array.from(m.values()).filter(v=>v.startsWith('='))),
    values:model.results.flatMap(s=>Array.from(s.cells.values()).map(v=>v.text))}));
  const plain=await check();
  assert.deepEqual(plain.tabs,['Files','Steps']);assert.deepEqual(plain.formulas,[]);
  assert.doesNotMatch(plain.values.join(' '),/Week|PRIVATE|Shows!|secrets|G18/);
  await openFile('With details.xlsx',detailed);
  await p.waitForFunction(()=>book.name==='With details');
  const full=await check();
  assert.deepEqual(full.tabs,['Files','Steps','Issues']);assert.deepEqual(full.formulas,[]);
  assert(full.values.includes('==PRIVATE.xlsx'));assert(full.values.includes('Shows!G18'));
  assert(!full.values.includes('600'));
  assert.deepEqual(traffic,[]);
});
