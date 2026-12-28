'use strict';
const {writeFileSync,mkdirSync}=require('node:fs');
const {resolve,join}=require('node:path');
const {pathToFileURL}=require('node:url');
require('./harness.cjs')('Grandstand sample, exported PivotTable and offline drill-down',async({p,run,browser,assert,click,press,exportFile,openFile})=>{
  await p.click('#file');await click('Grandstand pivot example');
  await p.waitForFunction(()=>book.name==='Grandstand');
  const state=()=>run(()=>({
    errors:model.results.map(t=>[...t.cells.values()].filter(c=>c.type===16).length),
    totals:[2,3].map(y=>[2,4,6,1].map(x=>+model.getCell(0,y+1,x+1).text)),
    pivot:book.sheets[0].pivotViews[0].range
  }));
  const initial=await state();
  assert.deepEqual(initial.errors,[0,0,0]);
  assert.deepEqual(initial.pivot,[0,6,9,18]);
  assert.deepEqual(initial.totals[0],[6718,5012,6338,18068]);
  assert.equal(initial.totals[1][3],9073);
  const source=await run(()=>serializeBook());
  const bytes=await exportFile('Excel workbook (.xlsx)');
  const select=async(page,label)=>{
    await page.click('#cell-B2 .dropdown');await page.getByRole('button',{name:label,exact:true}).click();
  };
  await select(p,'Tack');
  const filtered=await state();
  assert.deepEqual(filtered.errors,[0,0,0]);
  const independent=await run(()=>{
    const sums={Austin:0,Denver:0,Phoenix:0};
    for(let y=2;y<=91;y++)if(model.getCell(1,y,8).text==='Tack')sums[model.getCell(1,y,2).text]+=+model.getCell(1,y,6).text;
    return [...Object.values(sums),Object.values(sums).reduce((a,b)=>a+b)];
  });
  assert.deepEqual(filtered.totals[0],independent);
  await run(()=>applyMacro(book.macros[0].source));assert.deepEqual(await state(),initial);
  await run(()=>{switchTo(1);writeCells(()=>set(3,1,'10'));switchTo(0)});
  assert.equal((await state()).totals[0][3],18244);
  await press('Control+z');assert.deepEqual(await state(),initial);
  await openFile('Reopened.xlsx',bytes);await p.waitForFunction(()=>book.name==='Reopened');
  assert.deepEqual(await state(),initial);
  await select(p,'Tack');assert.deepEqual(await state(),filtered);
  if(process.argv.includes('--write')){
    const out=resolve(__dirname,'../examples'),release=resolve(__dirname,'../../release');
    for(const dir of [out,release])mkdirSync(dir,{recursive:true});
    writeFileSync(join(out,'Grandstand.khartoum'),source+'\n');writeFileSync(join(out,'Grandstand.xlsx'),bytes);
    const file=join(release,'Khartoum-Grandstand.html');
    const data=await run(async source=>{
      loadBook(JSON.parse(source));
      return toBase64(new Uint8Array(await portableFile().arrayBuffer()));
    },source);
    writeFileSync(file,Buffer.from(data,'base64'));
    const tab=await browser.newPage({offline:true,viewport:{width:1320,height:884}});
    const errors=[];
    tab.on('pageerror',err=>errors.push(err.message));
    tab.on('request',req=>{if(/^https?:/i.test(req.url()))errors.push('Network request')});
    await tab.goto(pathToFileURL(file).href,{timeout:60000});
    await tab.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
    if(process.env.SHOTS)await tab.screenshot({path:'/tmp/kh-grandstand.png'});
    await tab.locator('#cell-C19').dblclick();
    assert.deepEqual(await tab.evaluate(()=>[current().name,current().tables[0].range,raw(1,1),raw(1,30)]),['Details',[0,0,8,30],'Austin','Austin']);
    await tab.keyboard.press('Control+z');
    await tab.setViewportSize({width:390,height:844});
    await select(tab,'Tack');
    assert.equal(await tab.evaluate(()=>+model.getCell(0,3,2).text),independent.at(-1));
    assert.match(await tab.locator('#cell-B3').textContent(),/11,348/);
    assert.equal(await tab.locator('#cell-B3').evaluate(el=>el.getBoundingClientRect().right<=innerWidth),true);
    assert.ok(Math.abs(await tab.evaluate(()=>+model.getCell(0,3,9).text)-11348/18068)<1e-9);
    if(process.env.SHOTS)await tab.screenshot({path:'/tmp/kh-grandstand-mobile.png'});
    await tab.close();assert.deepEqual(errors,[]);
    console.log('Grandstand category check',independent);
  }
});
