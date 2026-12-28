'use strict';
const {mkdirSync,writeFileSync}=require('node:fs');
const {resolve,join}=require('node:path');
const {pathToFileURL}=require('node:url');
const {unzipSync,strFromU8}=require('fflate');
const ExcelJS=require('exceljs');
const write=process.argv.includes('--write');
require('./harness.cjs')('Tack Room sample, edits and independent XLSX reader',async({p,run,browser,assert,press,click,exportFile,openFile})=>{
  await p.click('#file');await click('Tack Room example');
  await p.waitForFunction(()=>book.name==='Tack Room');
  const totals=()=>run(()=>[1,3,7].map(x=>Number(model.getCell(0,5,x).text)));
  const initial=[18068,9073,430];
  assert.deepEqual(await totals(),initial);
  const inspect=()=>run(()=>({
    bad:model.results.map(t=>Array.from(t.cells.values()).filter(c=>c.type===16).length),
    groups:model.getCellArrayStructure(0,9,1).DynamicAnchor,pivot:model.getCellArrayStructure(0,18,1).DynamicAnchor,
    months:model.getCellArrayStructure(0,19,7).DynamicAnchor,
    chart:plotData(current(),current().plots[0]).series[0].data
  }));
  const expected={bad:[0,0,0],groups:[4,7],pivot:[5,5],months:[4,6],chart:[2356,3020,2954,3492,3746,2500]};
  assert.deepEqual(await inspect(),expected);
  const workbook=await run(()=>serializeBook());
  const buffers=await exportFile('Excel workbook (.xlsx)');
  const values=await exportFile('Excel values only (.xlsx)');
  const independent=new ExcelJS.Workbook();
  await independent.xlsx.load(buffers);
  const display=independent.worksheets[0],ledger=independent.worksheets[1],catalog=independent.worksheets[2];
  assert.equal(ledger.getTable('Orders').table.tableRef,'A1:I92');
  assert.equal(catalog.getTable('Products').table.tableRef,'A1:F8');
  assert.equal(display.getCell('B2').dataValidation.type,'list');
  assert.match(display.getCell('A9').formula,/^_xlfn\.GROUPBY\(Orders\[Item\]/);
  assert.match(display.getCell('A18').formula,/^_xlfn\.PIVOTBY\(/);
  assert.match(display.getCell('G19').formula,/^_xlfn\.LET\(_xlpm.t,/);
  assert.match(display.getCell('A5').formula,/_xlfn\.ANCHORARRAY\(A9\)/);
  assert.equal(display.getCell('A5').result,initial[0]);
  const items=new Map();
  for(let i=2;i<=8;i++){
    const row=catalog.getRow(i).values;
    items.set(row[1],{price:row[3],cost:row[4]});
  }
  let selected=0,sales=0,profit=0,units=0;
  for(let i=2;i<=91;i++){
    const row=ledger.getRow(i).values,item=items.get(row[3]);
    sales+=row[4]*item.price;
    profit+=row[4]*(item.price-item.cost);
    units+=row[4];
    if(row[2]==='Denver')selected+=row[4]*item.price;
  }
  assert.deepEqual([sales,profit,units],initial);
  assert.equal(selected,5012);
  const files=unzipSync(values);
  assert.ok(files['xl/charts/chart1.xml']);
  for(const file of Object.keys(files).filter(k=>/^xl\/worksheets\/sheet\d+.xml/.test(k)))
    assert.doesNotMatch(strFromU8(files[file]),/<f(?:\s|>)/);
  const fixed=new ExcelJS.Workbook();await fixed.xlsx.load(values);
  assert.equal(fixed.worksheets[0].getCell('A5').value,sales);
  const summary=await run(async()=>(await databaseCall('sheets','query',{sql:book.queries[0].sql})).rows);
  assert.deepEqual(summary.map(row=>row.slice(0,2)),[['Austin',6718],['Phoenix',6338],['Denver',5012]]);
  await p.click('#cell-B2 .dropdown');
  await p.getByRole('button',{name:'Denver',exact:true}).click();
  assert.equal((await totals())[0],selected);
  const denver=await inspect();
  assert.equal(denver.chart.reduce((a,b)=>a+b),selected);
  assert.deepEqual(denver.bad,[0,0,0]);
  assert.equal(await run(()=>model.getCell(0,22,5).text),'18068');
  assert.equal(await run(()=>applyMacro(book.macros[0].source)),1);
  assert.deepEqual(await totals(),initial);
  await run(()=>{switchTo(1);writeCells(()=>set(3,1,'10'))});
  assert.deepEqual(await totals(),[sales+176,profit+92,units+4]);
  await press('Control+z');assert.deepEqual(await totals(),initial);
  await run(()=>{switchTo(2);writeCells(()=>set(2,1,'69'))});
  assert.deepEqual(await totals(),[sales+69,profit+69,units]);
  await press('Control+z');assert.deepEqual(await totals(),initial);
  await openFile('Reloaded.xlsx',buffers);await p.waitForFunction(()=>book.name==='Reloaded');
  assert.deepEqual(await totals(),initial);assert.deepEqual(await inspect(),expected);
  assert.deepEqual(await run(()=>book.importWarnings||[]),[]);
  await run(()=>writeCells(()=>set(1,1,'Denver')));
  assert.equal((await totals())[0],selected);
  if(write){
    const out=resolve(__dirname,'../examples'),release=resolve(__dirname,'../../release');
    for(const dir of [out,release])mkdirSync(dir,{recursive:true});
    writeFileSync(join(out,'Tack-Room.khartoum'),workbook+'\n');
    writeFileSync(join(out,'Tack-Room.xlsx'),buffers);
    writeFileSync(join(out,'Tack-Room-values.xlsx'),values);
    const portable=join(release,'Khartoum-Tack-Room.html');
    const data=await run(async text=>{
      loadBook(JSON.parse(text));
      return toBase64(new Uint8Array(await portableFile().arrayBuffer()));
    },workbook);
    writeFileSync(portable,Buffer.from(data,'base64'));
    const tab=await browser.newPage({offline:true,viewport:{width:1320,height:884}});
    const errors=[];
    tab.on('pageerror',err=>errors.push(err.message));
    tab.on('request',req=>{if(/^https?:/i.test(req.url()))errors.push('Unexpected network request')});
    await tab.goto(pathToFileURL(portable).href);
    await tab.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
    assert.equal(await tab.evaluate(()=>book.name),'Tack Room');
    assert.equal(await tab.evaluate(()=>model.getCell(0,5,1).text),String(sales));
    if(process.env.SHOTS)await tab.screenshot({path:'/tmp/kh-tack-room.png'});
    await tab.setViewportSize({width:390,height:844});
    await tab.click('#cell-B2 .dropdown');await tab.getByRole('button',{name:'Denver',exact:true}).click();
    assert.equal(await tab.evaluate(()=>model.getCell(0,5,1).text),String(selected));
    if(process.env.SHOTS)await tab.screenshot({path:'/tmp/kh-tack-mobile.png'});
    await tab.close();assert.deepEqual(errors,[]);
    console.log('Verified the portable HTML on desktop and phone viewports with networking disabled.');
  }
});
