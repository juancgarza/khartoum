'use strict';
const fs=require('node:fs'),{join,resolve}=require('node:path'),{pathToFileURL}=require('node:url');
const {spawnSync}=require('node:child_process');
const {strFromU8,unzipSync}=require('fflate');
require('./harness.cjs')('Projector loan, named formulas, prepayments, chart and offline workbook',
async({browser,p,run,press,assert,go,click,openFile,exportFile})=>{
  await p.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
  const cells=ids=>run(list=>list.map(id=>valueAt(...position(id))),ids.split(' '));
  const edit=async(addr,v)=>{await go(addr);await p.keyboard.type(String(v));await press('Enter')};
  const tab=i=>p.locator('#tabs [data-sheet="'+i+'"]').click();
  const shot=async name=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-projector-'+name+'.png'})};
  const errors=()=>run(()=>model.results.map(t=>[...t.cells.values()].filter(c=>c.type===16).length));
  const clipped=async()=>assert.deepEqual(await p.locator('td[role=gridcell] > span:first-child').evaluateAll(nodes=>
    nodes.filter(el=>el.textContent&&el.clientWidth&&el.scrollWidth>el.clientWidth+1).map(el=>el.textContent)),[]);
  const close=(a,b)=>assert(Math.abs(Number(a)-b)<0.00001,a+' vs '+b);
  const inspect=async(extra=100)=>{
    const [pmt,principal,date,saving,months,count,interest,value,match]=await cells('H5 B8 D8 F8 H8 I13 I15 I17 H19');
    close(pmt,541.024612081835);close(principal,27000);
    assert.equal(match,'TOTALS MATCH');
    if(extra===100){
      assert.equal(date,'3/31/2031');assert.equal(months,'10');assert.equal(count,'50');
      close(saving,1029.56972064894);close(interest,4431.90700426116);close(value,10666.6666666667);
    }else{
      assert.equal(date,'4/30/2030');assert.equal(months,'21');assert.equal(count,'39');
      close(saving,1997.34561302324);close(interest,3464.13111188686);close(value,15360);
    }
    assert.deepEqual(await errors(),[0,0,0,0]);
    await clipped();
  };
  await p.click('#file');await click('Example gallery…');
  const gallery=p.getByRole('dialog',{name:'Example gallery'});
  await gallery.getByRole('tab',{name:'Projector'}).click();await shot('preview');
  await gallery.getByRole('button',{name:'Open example'}).click();await gallery.waitFor({state:'hidden'});
  assert.equal(await p.inputValue('#address'),'G5');await inspect();await shot('start');
  const initial=await run(()=>serializeBook());
  const pdf=await p.pdf({preferCSSPageSize:true,printBackground:true});
  const printed=spawnSync('pdftotext',['-layout','-','-'],{input:pdf});
  if(printed.status===0){
    const pages=printed.stdout.toString().split('\f').filter(t=>t.trim());
    assert.equal(pages.length,1);
    assert.match(pages[0],/\$1,029\.57/);assert.match(pages[0],/TOTALS MATCH/);
    assert.match(pages[0],/With extra\s+Scheduled/);assert.match(pages[0],/15\s+30\s+45\s+60/);
  }
  const xlsx=await exportFile('Excel workbook (.xlsx)'),files=unzipSync(xlsx);
  if(process.env.AUDIT_OUT)fs.writeFileSync(join(process.env.AUDIT_OUT,'Projector.xlsx'),xlsx);
  const xml=name=>strFromU8(files['xl/'+name+'.xml']);
  assert.match(xml('charts/chart1'),/Baseline.*?\$I\$3:\$I\$15/);
  for(const f of ['PPMT','IPMT','CUMIPMT','CUMPRINC'])assert(xml('worksheets/sheet3').includes(f+'('),f);
  assert.equal((xml('worksheets/sheet1').match(/<scenario /g)||[]).length,4);
  assert.match(xml('worksheets/sheet1'),/sqref="D8 F8 H8"/);
  assert.match(xml('worksheets/sheet4'),/SLN\(/);assert.match(xml('workbook'),/Loan_Payoff/);
  await edit('G5',250);await inspect(250);await shot('extra');
  await press('Control+z');await inspect();await press('Control+y');await inspect(250);
  await tab(1);await shot('payments');await clipped();
  assert.deepEqual(await run(()=>[2,3,4].map(y=>renderedValue(valueAt(1,y),numberAt(1,y),styleAt(1,y)))),
    ['Feb 28, 2027','Mar 31, 2027','Apr 30, 2027']);
  await edit('G3',50000);
  const [cash,principal,interest,paid]=await cells('F3 H3 D3 I3');
  close(cash,26627.725387918165);close(principal,27000);close(interest,168.75);close(paid,27168.75);
  assert.deepEqual(await cells('J3 A4 B4'),['0','','']);
  await edit('G4',200);await tab(0);
  assert.deepEqual(await cells('D8 H8 I13 H19'),['2/28/2027','59','1','TOTALS MATCH']);
  await tab(2);await clipped();await shot('baseline');
  await tab(3);await clipped();await shot('equipment');
  assert.deepEqual(await cells('D4 E4 E8 E12'),['6400','5120','26880','6400']);
  await edit('B4',10);assert.deepEqual(await cells('E4 E8 E17'),['2560','29440','6400']);
  await openFile('Projection.xlsx',xlsx);await p.waitForFunction(()=>book.name==='Projection');
  assert.equal(await run(()=>importChecks.get(book)?.changes||0),0);
  assert.deepEqual(await run(()=>[book.names.length,current().plots[0].sheet]),[10,'Baseline']);
  await inspect();await edit('G5',250);await inspect(250);
  const report=await run(()=>{const {report:r}=inspectExcelExport();return [r.checked,r.changes,r.issues.length]});
  assert(report[0]>=5762);assert.deepEqual(report.slice(1),[0,0]);
  if(!process.argv.includes('--write'))return;
  const out=resolve(__dirname,'../examples'),release=resolve(__dirname,'../../release');
  for(const dir of [out,release])fs.mkdirSync(dir,{recursive:true});
  fs.writeFileSync(join(out,'Projector.khartoum'),initial+'\n');
  fs.writeFileSync(join(out,'Projector.xlsx'),xlsx);
  fs.writeFileSync(join(release,'Khartoum-Projector.pdf'),pdf);
  const data=await run(async text=>{
    loadBook(decodeBook(JSON.parse(text)));
    return toBase64(new Uint8Array(await portableFile().arrayBuffer()));
  },initial);
  const target=join(release,'Khartoum-Projector.html');
  fs.writeFileSync(target,Buffer.from(data,'base64'));
  const page=await browser.newPage({offline:true,viewport:{width:1024,height:865}});
  const faults=[];
  page.on('pageerror',e=>faults.push(e.message));
  page.on('request',r=>{if(/^https?:/i.test(r.url()))faults.push('Network request')});
  await page.goto(pathToFileURL(target).href,{timeout:60000});
  await page.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
  close(await page.evaluate(()=>valueAt(5,7)),1029.56972064894);
  await page.fill('#address','G5');await page.keyboard.press('Enter');
  await page.keyboard.type('250');await page.keyboard.press('Enter');
  assert.deepEqual(await page.evaluate(()=>[valueAt(3,7),valueAt(8,12),valueAt(7,18)]),['4/30/2030','39','TOTALS MATCH']);
  await page.close();assert.deepEqual(faults,[]);
},{offline:true});
