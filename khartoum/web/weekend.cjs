'use strict';
const fs=require('node:fs'),{resolve,join}=require('node:path'),{pathToFileURL}=require('node:url');
require('./harness.cjs')('Weekend ticket ledger, AutoSum, undo, Quick Analysis and Excel',
async({browser,p,run,assert,press,click,go,menu,exportFile,openFile})=>{
  await p.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
  const shot=async label=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-weekend-'+label+'.png'})};
  const cells=addresses=>run(ids=>ids.map(id=>valueAt(...position(id))),addresses.split(' '));
  const initialState=async()=>{
    assert.deepEqual(await cells('I2 I4 I5 I6 I7 I8 A10 E8'),['2540','395','390','135','135','Opera','Fill the totals','']);
    assert.equal(await run(()=>current().rules[0].rule.type),'DataBar');
    const guide=fs.readFileSync(join(__dirname,'../docs/excel.md'),'utf8');
    const text=guide.split('## Quick Analysis')[1].split('\x60\x60\x60text\n')[1].split('\n\x60\x60\x60')[0];
    assert.equal(await run(()=>seq(7).map(y=>seq(4).map(x=>raw(x,y)).join('\t')).join('\n')),text);
  };
  await p.click('#file');await click('Example gallery…');
  const gallery=p.getByRole('dialog',{name:'Example gallery'});
  await gallery.getByRole('tab',{name:'Weekend'}).click();await shot('gallery');
  await gallery.getByRole('button',{name:'Open example'}).click();
  await gallery.waitFor({state:'hidden'});
  assert.equal(await p.locator('#address').inputValue(),'B2:E8');
  await initialState();await shot('start');
  const clipped=()=>p.locator('td[role=gridcell] > span:first-child').evaluateAll(cells=>
    cells.filter(el=>el.textContent&&el.clientWidth&&el.scrollWidth>el.clientWidth).map(el=>el.textContent));
  assert.deepEqual(await clipped(),[]);
  const initial=await run(()=>serializeBook()),xlsx=await exportFile('Excel workbook (.xlsx)');
  async function total(){
    assert.deepEqual(await cells('B8 C8 D8 E2 E3 E4 E5 E6 E7 E8 A10'),
      ['790','1055','695','575','565','360','390','360','290','2540','All totals match']);
    assert.equal(await p.locator('#toast').innerText(),'AutoSum added 10 formulas.');
  }
  await press('Alt+=');await total();await shot('done');assert.deepEqual(await clipped(),[]);
  await go('B6');await p.keyboard.type('130');await press('Enter');
  assert.deepEqual(await cells('C6 I2 E8 A10'),['145','2560','2560','All totals match']);
  await press('Control+z');await press('Control+z');await initialState();
  assert.equal(await run(()=>serializeBook()),initial);
  await go('A1:D7');await press('Control+q');
  const dlg=p.getByRole('dialog',{name:'Quick Analysis'});
  await dlg.getByRole('tab',{name:'Tables'}).click();
  await dlg.getByRole('button',{name:'PivotTable',exact:true}).click();
  await dlg.getByLabel('Values',{exact:true}).selectOption('2');await shot('pivot');
  await dlg.locator('.primary').click();await dlg.waitFor({state:'hidden'});
  assert.deepEqual(await cells('A2 B2 A3 B3 B4 B5 B6'),['Opera','395','Regal','390','135','135','1055']);
  await openFile('Weekend Excel.xlsx',xlsx);
  await p.waitForFunction(()=>book.name==='Weekend Excel');
  await initialState();
  await go('B2:E8');await menu('AutoSum','SUM');await total();
  await go('E7');await p.keyboard.type('301');await press('Enter');
  assert.equal((await cells('A10'))[0],'Check your totals');
  if(!process.argv.includes('--write'))return;
  const out=resolve(__dirname,'../examples'),release=resolve(__dirname,'../../release');
  for(const dir of [out,release])fs.mkdirSync(dir,{recursive:true});
  fs.writeFileSync(join(out,'Weekend.khartoum'),initial+'\n');
  fs.writeFileSync(join(out,'Weekend.xlsx'),xlsx);
  const data=await run(async text=>{
    loadBook(decodeBook(JSON.parse(text)));
    return toBase64(new Uint8Array(await portableFile().arrayBuffer()));
  },initial);
  const target=join(release,'Khartoum-Weekend.html');
  fs.writeFileSync(target,Buffer.from(data,'base64'));
  const phone=await browser.newPage({offline:true,viewport:{width:390,height:844}});
  const errors=[];
  phone.on('pageerror',e=>errors.push(e.message));
  phone.on('request',r=>{if(/^https?:/i.test(r.url()))errors.push('Network request')});
  await phone.goto(pathToFileURL(target).href,{timeout:60000});
  await phone.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
  assert.equal(await phone.evaluate(()=>valueAt(8,1)),'2540');
  assert.equal(await phone.evaluate(()=>book.macros?.[0]?.source),fs.readFileSync(join(__dirname,'../ticket-sales.khm'),'utf8'));
  assert(await phone.evaluate(()=>document.querySelector('tr[data-y="7"] td[data-x="4"]').getBoundingClientRect().right<=innerWidth));
  if(process.env.SHOTS)await phone.screenshot({path:'/tmp/kh-weekend-phone.png'});
  await phone.fill('#address','B2:E8');await phone.keyboard.press('Enter');
  await phone.keyboard.press('Alt+=');
  assert.equal(await phone.evaluate(()=>valueAt(0,9)),'All totals match');
  await phone.close();assert.deepEqual(errors,[]);
},{offline:true});
