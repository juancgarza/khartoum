'use strict';
const fs=require('node:fs'),{join}=require('node:path'),{unzipSync}=require('fflate');
require('./harness.cjs')('Show changes · saved intervals, reversed edits, formula paths, recalculation, redacted Excel and local permissions',
async({p,run,assert,go,click,menu,press})=>{
  const dialog=p.getByRole('dialog',{name:'Show changes',exact:true});
  const why=p.getByRole('dialog',{name:'Explain interval',exact:true});
  const desk=p.locator('.agent-workbench[open]');
  const button=(root,name)=>root.getByRole('button',{name,exact:true});
  const hit=(name,root=dialog)=>button(root,name).click({timeout:7500});
  const check=(root,name)=>root.getByRole('checkbox',{name});
  const row=index=>dialog.getByRole('button',{name:new RegExp('^Interval '+index+' ·')});
  const read=(root,selector)=>root.locator(selector).innerText();
  const range=dialog.getByLabel('History range');
  const state=()=>run(()=>[serializeBook(),undo.length,model.lastCalculation,storageState.latest.revision]);
  const shot=async tag=>{if(process.env.AUDIT_OUT&&process.env.SHOTS)
    await p.screenshot({path:join(process.env.AUDIT_OUT,'history-'+tag+'.png')})};
  const scan=async()=>{
    await hit('Compare versions');await dialog.locator('.hs-grid,.problem:not(:empty)').first().waitFor({timeout:35000});
    assert.equal(await read(dialog,'.problem'),'');
  };
  const download=async(root,name)=>{
    const d=p.waitForEvent('download');await hit(name,root);return fs.readFileSync(await (await d).path());
  };
  const excelText=bytes=>Object.entries(unzipSync(bytes)).filter(([k])=>k.endsWith('.xml')).map(([,v])=>Buffer.from(v).toString()).join('\n');
  const fit=async(root,tag)=>{
    for(const width of [320,360,390,560,690,720,735,768,920,1310]){
      await p.setViewportSize({width,height:853});
      const overflow=await root.evaluate(el=>[el,...el.querySelectorAll('form, form>section,.hs-grid,.hs-preview,.hs-fields,.hs-filters,.hs-columns,.hs-change,.hs-detail,.hs-caption,.aw-view,.ch-body,.ch-row,.hs-notice,form>.row:last-child')]
        .filter(n=>n.scrollWidth>n.clientWidth+1).map(n=>[n.className,n.scrollWidth,n.clientWidth]));
      if([320,390,768,1310].includes(width)||overflow.length)await shot(tag+'-'+width);
      assert.deepEqual(overflow,[],tag+' '+width+' '+JSON.stringify(overflow));
    }
  };
  const net=[];p.on('request',r=>{if(/^https?:/i.test(r.url()))net.push(r.url())});
  await p.waitForFunction(()=>window.khartoumReady);
  await menu('Review','Show changes…');
  await button(dialog,'Save a version…').waitFor();assert.match(await dialog.innerText(),/no saved versions/);
  await press('Escape');
  await run(async()=>{
    loadBook(encoreWorkbook(true));
    await createVersion('Opening terms');
    const price=amount=>put(book.sheets[1],2,5,String(amount));
    change(()=>price(12));await createVersion('Price cut');
    change(()=>put(book.sheets[1],2,4,'120'));await createVersion('Added 20 seats');
    change(()=>put(book.sheets[1],2,6,'0.25'));await createVersion('Revised split');
    change(()=>put(book.sheets[0],2,4,'=MAX(400,ROUND(A5*E8,2))'));await createVersion('Minimum payment');
    change(()=>{price(15);put(book.sheets[1],2,4,'100');put(book.sheets[1],2,6,'0.2');put(book.sheets[0],2,4,'=ROUND(A5*E8,2)')});
    await storageState.pending;
  });
  await go('Settlement!E5');const original=await state();
  assert.equal(await run(()=>valueAt(4,4)),'1200');
  await menu('Review','Show changes…');
  assert.equal(await range.inputValue(),'Settlement!E5');
  await check(dialog,'Named versions only').check();await fit(dialog,'setup');
  await range.fill('A1:XFD1');await hit('Compare versions');assert.match(await read(dialog,'.problem'),/4,096/);
  await range.fill('E5');await scan();await fit(dialog,'series');
  assert.match(await read(dialog,'.hs-heading'),/5 of 5 intervals compared · 5 changes/);
  assert.equal(await dialog.locator('.hs-point').count(),6);
  assert.deepEqual(await dialog.locator('.hs-point').evaluateAll(points=>points.map(p=>p.title.split(' · ').at(-1))),
    ['1200','960','1152','1080','1040','1200']);
  assert.deepEqual(await dialog.locator('.hs-point.hs-lit').evaluateAll(points=>points.map(b=>b.dataset.version)),['1','0']);
  await dialog.getByRole('button',{name:/^Opening terms ·/}).click();
  assert.equal(await row(5).getAttribute('aria-pressed'),'true');
  assert.match(await read(dialog,'.hs-label'),/Opening terms → Price cut/);
  assert.match(await read(dialog,'.hs-changes'),/1200.*960/s);
  await hit('Explain interval…');await hit('Explain change',why);assert.match(await read(why,'.problem'),/Allow formula access/);
  const permit=check(why,/Allow formula access/);
  await permit.check();await hit('Explain change',why);
  await why.locator('.ch-results,.problem:not(:empty)').first().waitFor({timeout:30000});
  assert.equal(await read(why,'.problem'),'');assert.match(await read(why,'.ch-lead'),/−\$240\.00/);
  await fit(why,'explain');
  assert.equal(await why.getByRole('button',{name:/Review|Apply|restore|target/i}).count(),0);
  assert.match(await read(why,'.ch-body'),/Inputs!C6/);
  await hit('All combinations (2)',why);assert.match(await read(why,'.ch-body'),/\$960\.00/);
  const evidence=await download(why,'Excel report');
  assert.doesNotMatch(excelText(evidence),/Opening terms|Price cut|Revised split|Minimum payment/);
  await hit('Back to changes',why);assert.deepEqual(await state(),original);
  await row(2).click();await hit('Explain interval…');
  assert.equal(await permit.isChecked(),false);
  await permit.check();await hit('Explain change',why);
  await why.locator('.problem:not(:empty)').waitFor();assert(!await permit.isChecked());
  await check(why,/Include one revised formula/).check();await permit.check();await hit('Explain change',why);
  await why.locator('.ch-results,.problem:not(:empty)').first().waitFor({timeout:35000});
  assert.equal(await read(why,'.problem'),'');
  assert.match(await read(why,'.ch-lead'),/−\$40\.00/);assert.match(await read(why,'.ch-body'),/MAX\(400/);
  await shot('contract');await hit('Back to changes',why);assert.deepEqual(await state(),original);
  const report=await download(dialog,'Excel report');
  const safe=excelText(report);
  assert.doesNotMatch(safe,/Opening terms|Price cut|Minimum payment|<v>1080<|<v>1040<|MAX\(400/);
  assert.match(safe,/Result changed/);
  await check(dialog,'Include numbers and logical values in Excel').check();
  const detail=await download(dialog,'Excel report'),text=excelText(detail);
  assert.match(text,/<v>1080</);assert.match(text,/<v>1040</);
  assert.doesNotMatch(text,/Opening terms|Minimum payment|MAX\(400/);
  if(process.env.AUDIT_OUT)for(const [filename,data] of [['History',report],['History-Detail',detail],['History-Proof',evidence]])
    fs.writeFileSync(join(process.env.AUDIT_OUT,filename+'.xlsx'),data);
  await hit('Change range');await range.fill('Settlement!A5:E8');
  await dialog.getByLabel('Start from').selectOption('1');await dialog.getByLabel('Earlier versions',{exact:true}).selectOption('2');
  await scan();assert.equal(await dialog.locator('.hs-interval').count(),2);
  assert.match(await read(dialog,'.hs-label'),/Revised split → Minimum payment/);
  await hit('Formulas (1)');assert.doesNotMatch(await dialog.innerText(),/MAX\(400/);
  await hit('Change range');await check(dialog,/Show text and formula/).check();await scan();
  await hit('Formulas (1)');assert.match(await read(dialog,'.hs-sources'),/MAX\(400/);
  await fit(dialog,'range');await hit('Compare with current…');
  assert.equal(await desk.getByLabel('Worksheet range').inputValue(),'Settlement!A5:E8');
  assert.match(await desk.innerText(),/Revised split\.khartoum/);
  const access=check(desk,/Compare formulas and visible/);assert(!await access.isChecked());
  await access.check();await hit('Compare range',desk);await desk.locator('.wm-review').waitFor({timeout:30000});
  assert.match(await desk.innerText(),/14 of 20 cells unchanged/);
  await press('Escape');assert.deepEqual(await state(),original);
  await p.click('#file');await click('Version history…');await click('Show changes…');
  await range.waitFor();await press('Escape');assert.deepEqual(await state(),original);
  assert.deepEqual(net,[]);
});
