'use strict';
const fs=require('node:fs'),path=require('node:path');
const {pathToFileURL}=require('node:url');
const {unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Forecast sheet, holdout verification and Excel round trip',async({run,p,menu,press,go,click,assert,exportFile,openFile,browser})=>{
  await run(()=>{
    const values=[142,163,219,308,347,402,438,412,364,313,268,176,
      168,198,255,312,395,417,482,443,413,328,291,195,
      214,229,280,376,409,480,501,469,431,389,296,257];
    const s=sheet('Riding school',[['Month','Lesson bookings'],...values.map((n,j)=>[
      String(Date.UTC(2024,j,1)/86400000+25569),String(n)])]);
    s.widths={0:160,1:180};s.heights={0:38};s.freezeRows=1;s.hideGrid=true;
    for(let y=0;y<s.rows.length;y++)for(let x=0;x<2;x++)s.styles[ref(x,y)]=y?
      {bg:y%2?'#fff7f2':'#ffffff',color:'#381e26',numFmt:x?'#,##0':'mmm yyyy',align:x?'right':'left'}:
      {bg:x?'#301a23':'#c01539',color:'white',bold:true};
    loadBook({name:'Paddock',index:0,sheets:[s]});
  });
  await menu('Data','Forecast sheet…');
  const panel=p.locator('.forecast-panel');
  const ok=panel.locator('.primary'),field=name=>panel.getByLabel(name,{exact:true});
  const valid=async()=>assert.equal(await ok.isDisabled(),false,await panel.locator('.problem').textContent());
  await valid();
  assert.equal(await panel.locator('.forecast-summary b').last().textContent(),'12');
  assert.equal(await panel.locator('.forecast-interval').count(),1);
  const initial=await panel.locator('.forecast-summary b').allTextContents();
  const input=async(name,value)=>{
    await field(name).fill(String(value));await field(name).dispatchEvent('change');
  };
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-forecast-panel.png'});
  await field('Seasonality').selectOption('-1');
  await input('Cycle length',100);
  assert(await ok.isDisabled());assert.match(await panel.locator('.problem').textContent(),/shorter/);
  await input('Cycle length',6);await valid();
  assert.equal(await panel.locator('.forecast-summary b').last().textContent(),'6');
  await field('Chart type').selectOption('column');
  assert.equal(await panel.locator('.forecast-interval').count(),0);
  await field('Chart type').selectOption('line');
  await field('Seasonality').selectOption('1');
  await panel.locator('summary').click();await input('Test periods',3);
  await valid();
  assert.match(await panel.locator('.forecast-summary').textContent(),/Test MAE/);
  assert.equal(await run(()=>book.sheets.length),1);
  await ok.click();assert.equal(await run(()=>book.sheets.length),2);
  const holdout=await run(()=>{
    const n=(x,y)=>+model.getCell(1,y,x+1).text;
    return [n(3,14),[49,50,51].reduce((sum,r)=>sum+Math.abs(n(1,r)-n(2,r)),0)/3];
  });
  assert(Math.abs(holdout[0]-holdout[1])<1e-7,String(holdout));
  await press('Control+z');assert.equal(await run(()=>book.sheets.length),1);
  await menu('Data','Forecast sheet…');
  assert.deepEqual(await panel.locator('.forecast-summary b').allTextContents(),initial);
  await ok.click();
  const state=()=>run(()=>{
    const s=book.index,read=(col,row)=>+model.getCell(s,row,col+1)?.text;
    return {errors:model.results.map(t=>[...t.cells.values()].filter(c=>c.type===16).length),
      period:read(7,4),first:[read(2,52),read(3,52),read(4,52)],anchor:model.getCellArrayStructure(s,52,3).DynamicAnchor,
      last:read(2,57),caption:read(1,14),chart:current().plots[0].kind};
  });
  const baseline=await state();
  assert.deepEqual(baseline.errors,[0,0]);
  assert.equal(baseline.period,12);
  assert.equal(baseline.chart,'line');assert.deepEqual(baseline.anchor,[1,6]);
  assert.equal(baseline.first[0],baseline.caption);
  assert.equal(initial[0],Math.round(baseline.caption).toLocaleString('en-US'));
  assert(Math.abs(baseline.first[2]+baseline.first[1]-2*baseline.caption)<1e-8);
  console.log('Paddock forecast',baseline);
  const serialized=await run(()=>serializeBook());
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-forecast.png'});
  const bytes=await exportFile('Excel workbook (.xlsx)');
  const parts=unzipSync(bytes),xml=strFromU8(parts['xl/worksheets/sheet2.xml']);
  assert.match(xml,/_xlfn\.FORECAST\.ETS\.CONFINT/);assert.match(xml,/_xlfn\.FORECAST\.ETS\.SEASONALITY/);
  assert.match(strFromU8(parts[Object.keys(parts).find(n=>/^xl\/charts\/chart\d+\.xml$/.test(n))]),/lineChart/);
  await go('H3');await p.keyboard.type('80%');await press('Enter');
  const narrow=await state();
  assert.equal(narrow.first[0],baseline.first[0]);assert(narrow.first[2]<baseline.first[2]);
  await press('Control+z');assert.deepEqual(await state(),baseline);
  await run(()=>{switchTo(0);writeCells(()=>set(1,36,'319'));switchTo(1)});
  assert.notEqual((await state()).first[0],baseline.first[0]);
  await openFile('Paddock reopen.xlsx',bytes);
  await p.waitForFunction(()=>book.name==='Paddock reopen');
  const reopened=await state();
  assert.deepEqual(reopened.errors,baseline.errors);
  assert.deepEqual(reopened.anchor,baseline.anchor);
  assert(Math.abs(reopened.last-baseline.last)<1e-7);
  assert.equal(await p.locator('#charts .forecast-interval').count(),1);
  if(process.argv.includes('--write')){
    const release=path.resolve(__dirname,'../../release'),examples=path.resolve(__dirname,'../examples');
    for(const dir of [examples,release])fs.mkdirSync(dir,{recursive:true});
    fs.writeFileSync(path.join(examples,'Paddock.khartoum'),serialized+'\n');
    fs.writeFileSync(path.join(examples,'Paddock.xlsx'),bytes);
    const html=await run(async source=>{
      loadBook(JSON.parse(source));
      return toBase64(new Uint8Array(await portableFile().arrayBuffer()));
    },serialized);
    const file=path.join(release,'Khartoum-Paddock.html');
    fs.writeFileSync(file,Buffer.from(html,'base64'));
    const tab=await browser.newPage({offline:true,viewport:{width:390,height:844}});
    const errors=[];
    tab.on('pageerror',err=>errors.push(err.message));
    tab.on('request',req=>{if(/^https?:/i.test(req.url()))errors.push('Network request')});
    await tab.goto(pathToFileURL(file).href,{timeout:60000});
    await tab.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
    if(process.env.SHOTS)await tab.screenshot({path:'/tmp/kh-forecast-mobile.png'});
    assert(await tab.locator('.forecast-interval').evaluate(node=>node.getBoundingClientRect().right<innerWidth));
    const point=await tab.evaluate(()=>+model.getCell(1,52,3).text);
    assert.equal(point,baseline.first[0]);
    assert.deepEqual(errors,[]);await tab.close();
  }
});
