'use strict';
const fs=require('node:fs'),{resolve}=require('node:path');
require('./harness.cjs')('Earlier file · preserve saved Excel results, pick local versions, require permission and keep the worksheet intact',
async({p,run,assert,menu,go,click,openFile,press})=>{
  const desk=p.locator('.agent-workbench[open]'),compare=p.locator('.compare-dialog[open]');
  const picker=p.getByRole('dialog',{name:'Choose a saved version'});
  const hit=(root,name)=>root.getByRole('button',{name,exact:true}).click();
  const check=label=>desk.getByRole('checkbox',{name:label});
  const comparePermit=check(/Compare formulas and visible/),explainPermit=check(/Allow formula access/);
  const strict=check(/Require matching saved results/);
  const snapshot=()=>run(()=>[serializeBook(),undo.length,model.lastCalculation]);
  const earlier=name=>fs.readFileSync(resolve(__dirname,'../examples/Encore'+name+'.xlsx'));
  const fileCompare=async()=>{
    await p.click('#file');await click('Compare with file…');
    await p.setInputFiles('#upload',{name:'Early.xlsx',mimeType:'application/octet-stream',buffer:earlier('-Earlier')});
    await compare.waitFor();
  };
  const fit=async(root,query,tag)=>{
    for(const width of [320,390,680,768,914,1024,1250]){
      await p.setViewportSize({width,height:805});
      const size=await root.evaluate((node,q)=>[node,...node.querySelectorAll(q)]
        .map(el=>[el.className,el.scrollWidth-el.clientWidth]).filter(([,w])=>w>1),query);
      if(process.env.AUDIT_OUT&&process.env.SHOTS&&([320,1250].includes(width)||size.length))
        await p.screenshot({path:resolve(process.env.AUDIT_OUT,tag+'-'+width+'.png')});
      assert.deepEqual(size,[],tag+' '+width+' '+JSON.stringify(size));
    }
  };
  await p.waitForFunction(()=>window.khartoumReady);
  await openFile('Current.xlsx',earlier(''));await p.waitForFunction(()=>book.importKind==='xlsx');
  await go('Settlement!E5');
  const start=await snapshot();
  await fileCompare();await fit(compare,'form,form>.row:last-child,.compare-sides','early-file');
  await hit(compare,'Explain a change…');
  assert(!await explainPermit.isChecked());assert.match(await desk.innerText(),/Early\.xlsx/);
  await strict.check();await explainPermit.check();await hit(desk,'Explain change');
  await desk.locator('.ch-results').waitFor({timeout:30000});
  assert.match(await desk.locator('.ch-evidence').textContent(),/Both saved results match/);
  await press('Escape');assert.deepEqual(await snapshot(),start);
  await go('Settlement!A5:E8');await fileCompare();await hit(compare,'Compare a range…');
  assert.equal(await desk.getByLabel('Worksheet range').inputValue(),'Settlement!A5:E8');
  assert(!await comparePermit.isChecked());
  await check(/Require every formula/).check();await comparePermit.check();await hit(desk,'Compare range');
  await desk.locator('.wm-review').waitFor({timeout:30000});
  assert.match(await desk.innerText(),/14 of 20 cells unchanged/);
  await press('Escape');assert.deepEqual(await snapshot(),start);
  await run(async()=>{
    await createVersion('Other workbook');
    loadBook({name:'Trial',index:0,sheets:[sheet('Plan',[['100','4','=A1*B1']])]});
    await createVersion('Opening <script>');
    writeCells(()=>set(0,0,'130'));
    await createVersion('Second');
  });
  await go('Plan!C1');const edited=await snapshot();
  await p.click('#file');await click('Version history…');
  await hit(p.locator('.library-dialog[open]'),'Compare Opening <script>');
  await hit(compare,'Explain a change…');assert(!await explainPermit.isChecked());
  assert.match(await desk.innerText(),/Opening <script>\.khartoum/);
  await explainPermit.check();await strict.check();await hit(desk,'Saved versions…');
  await picker.getByRole('button',{name:/Use Second/}).waitFor();
  assert.doesNotMatch(await picker.innerText(),/Other workbook/);
  await picker.getByLabel('Find a saved version').fill('opening');
  assert.equal(await picker.locator('.library-row').count(),1);
  await picker.getByRole('button',{name:/Use Opening/}).click();
  assert(!await explainPermit.isChecked());assert(!await strict.isChecked());
  await fit(desk,'.aw-view,.ch-source,.aw-baseline','early-saved');
  await hit(desk,'Explain change');assert.match(await desk.locator('.problem').innerText(),/Allow formula access/);
  await explainPermit.check();await hit(desk,'Explain change');
  await desk.locator('.ch-results').waitFor({timeout:30000});
  assert.match(await desk.locator('.ch-lead').innerText(),/400.*520/s);
  const d=p.waitForEvent('download');await hit(desk,'Save recipe');
  const saved=fs.readFileSync(await (await d).path(),'utf8');
  assert.doesNotMatch(saved,/Opening|Other workbook|Second|\.khartoum/);
  await press('Escape');assert.deepEqual(await snapshot(),edited);
  await menu('Review','Compare a range…');await hit(desk,'Saved versions…');
  const removed=picker.getByRole('button',{name:/Use Second/});await removed.waitFor();
  await run(async()=>removeLibraryItem((await libraryEntries(true)).find(v=>v.label==='Second'),true));
  await removed.click();await picker.getByText(/no longer available/).waitFor();
  await press('Escape');assert(!await comparePermit.isChecked());
  await hit(desk,'Saved versions…');await picker.getByRole('button',{name:/Use Opening/}).click();
  assert(!await comparePermit.isChecked());await comparePermit.check();await hit(desk,'Compare range');
  await desk.locator('.wm-review').waitFor();assert.equal(await desk.locator('.wm-row').count(),1);
  await press('Escape');assert.deepEqual(await snapshot(),edited);
  const leak=await run(async()=>{
    const first=(await savedVersionIndex(book._id))[0];
    loadBook({name:'Unrelated',index:0,sheets:[sheet('Other',[['122']])]});
    try{await savedVersionFile(first);return true}catch{return false}
  });
  assert(!leak);
});
