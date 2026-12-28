'use strict';
const fs=require('node:fs'),{resolve,join}=require('node:path'),{pathToFileURL}=require('node:url');
const {spawnSync}=require('node:child_process');
require('./harness.cjs')('Matinee, refreshable local sales by date, Excel queries and printable dashboard',
async({browser,p,run,assert,press,click,go,menu,openFile})=>{
  await p.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
  const shot=async name=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-matinee-'+name+'.png'})};
  const cells=ids=>run(list=>list.map(id=>valueAt(...position(id))),ids.split(' '));
  const tab=i=>p.locator('#tabs [data-sheet="'+i+'"]').click();
  const edit=async(addr,value)=>{await go(addr);await p.keyboard.type(value);await press('Enter')};
  const refresh=async()=>{
    await menu('Data','Refresh All');
    await p.waitForFunction(()=>!refreshingQueries);
    assert.equal(await p.locator('#toast').innerText(),'Refreshed 1 linked result');
  };
  const check=async(minimum,orders,tickets,gross,day='Saturday',state='UP TO DATE')=>{
    assert.deepEqual(await cells('B5 C5 E5 H5 H10 H11 D16 E16 F16'),
      [minimum,tickets,gross,day,orders+' of 22 orders',state,orders,tickets,gross].map(String));
    assert.deepEqual(await cells('C9 C10 C11 C12 C13 C14 C15'),
      ['Monday','Tuesday','Wednesday','Thursday','Friday','Saturday','Sunday']);
    const modelState=await run(()=>[queryTableLinks().length,book.transforms.map(t=>t.name),
      model.results.some(t=>[...t.cells.values()].some(c=>c.type===16))]);
    assert.deepEqual(modelState,[1,['Admissions','Opening week'],false]);
    const clipped=await p.locator('td[role=gridcell] > span:first-child').evaluateAll(cells=>
      cells.filter(el=>el.textContent&&el.clientWidth&&el.scrollWidth>el.clientWidth).map(el=>el.textContent));
    assert.deepEqual(clipped,[]);
  };
  await p.click('#file');await click('Example gallery…');
  const gallery=p.getByRole('dialog',{name:'Example gallery'});
  await gallery.getByRole('tab',{name:'Matinee'}).click();await shot('preview');
  await gallery.getByRole('button',{name:'Open example'}).click();await gallery.waitFor({state:'hidden'});
  assert.equal(await p.locator('#address').inputValue(),'B5');
  await check(1,22,95,2358);await shot('start');
  const initial=await run(()=>serializeBook());
  const pdf=await p.pdf({preferCSSPageSize:true,printBackground:true});
  const printed=spawnSync('pdftotext',['-layout','-','-'],{input:pdf});
  if(printed.status===0){
    const pages=printed.stdout.toString().split('\f').filter(t=>t.trim());
    assert.equal(pages.length,1);assert.match(pages[0],/WEEK TOTAL\s+22\s+95\s+\$2,358/);
    assert.match(pages[0],/22 of 22 orders/);assert.match(pages[0],/UP TO DATE/);
    assert.doesNotMatch(pages[0],/VS-1001/);
  }
  await p.click('#export');await click('Excel with Power Query…');
  const dialog=p.getByRole('dialog',{name:'Excel with Power Query',exact:true});
  assert.match(await dialog.locator('.power-counts').textContent(),/2 of 2 queries · 1 result table/);
  const download=p.waitForEvent('download');
  await dialog.getByRole('button',{name:'Download XLSX'}).click();
  const xlsx=fs.readFileSync(await (await download).path());
  await edit('B5','4');await check(4,22,95,2358,'Saturday','REFRESH NEEDED');await shot('pending');
  await refresh();await check(4,12,74,1878);await shot('groups');
  assert.deepEqual(await cells('E9 E10 E11 E12 E13 E14 E15'),['0','12','0','5','19','28','10']);
  await press('Control+z');await check(4,22,95,2358,'Saturday','REFRESH NEEDED');
  await press('Control+z');await check(1,22,95,2358);
  await tab(1);await edit('A2','2027-01-06');await tab(0);
  await check(1,22,95,2358,'Saturday','REFRESH NEEDED');
  await refresh();await check(1,22,95,2358);
  assert.deepEqual(await cells('D11 E11 F11'),['1','3','54']);
  await tab(1);await edit('D2','20');await tab(0);
  await refresh();await check(1,22,95,2364);
  await openFile('Reopened.xlsx',xlsx);await p.waitForFunction(()=>book.name==='Reopened');
  await check(1,22,95,2358);
  assert.equal(await run(()=>importChecks.get(book)?.changes||0),0);
  await edit('B5','9');await refresh();await check(9,1,9,216);await shot('one');
  await edit('B5','12');await refresh();await check(12,0,0,0,'No orders');await shot('empty');
  await edit('B5','1');await refresh();await check(1,22,95,2358);
  if(!process.argv.includes('--write'))return;
  const out=resolve(__dirname,'../examples'),release=resolve(__dirname,'../../release');
  for(const dir of [out,release])fs.mkdirSync(dir,{recursive:true});
  fs.writeFileSync(join(out,'Matinee.khartoum'),initial+'\n');
  fs.writeFileSync(join(out,'Matinee.xlsx'),xlsx);
  fs.writeFileSync(join(release,'Khartoum-Matinee.pdf'),pdf);
  const data=await run(async text=>{
    loadBook(decodeBook(JSON.parse(text)));
    return toBase64(new Uint8Array(await portableFile().arrayBuffer()));
  },initial);
  const target=join(release,'Khartoum-Matinee.html');
  fs.writeFileSync(target,Buffer.from(data,'base64'));
  const page=await browser.newPage({offline:true,viewport:{width:1024,height:865}});
  const errors=[];
  page.on('pageerror',e=>errors.push(e.message));
  page.on('request',r=>{if(/^https?:/i.test(r.url()))errors.push('Network request')});
  await page.goto(pathToFileURL(target).href,{timeout:60000});
  await page.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
  assert.equal(await page.evaluate(()=>valueAt(4,4)),'2358');
  await page.fill('#address','B5');await page.keyboard.press('Enter');
  await page.keyboard.type('4');await page.keyboard.press('Enter');
  await page.evaluate(()=>refreshQueries(book.sheets));
  assert.deepEqual(await page.evaluate(()=>[valueAt(4,4),valueAt(7,10)]),['1878','UP TO DATE']);
  await page.close();assert.deepEqual(errors,[]);
},{offline:true});
