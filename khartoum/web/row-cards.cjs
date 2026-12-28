const {writeFileSync,mkdirSync}=require('node:fs');
const {resolve,join}=require('node:path');
const {pathToFileURL}=require('node:url');
require('./harness.cjs')('Create and maintain a live sheet of row cards',async({p,run,browser,assert,go,menu,click,press})=>{
  await run(()=>{loadBook(tackRoomWorkbook());switchTo(2)});
  await go('C2');await menu('Data','Row cards…');
  const panel=p.locator('.record-builder');
  assert.equal(await panel.locator('.card-preview').first().textContent(),'Saddle padLeather reinsLead rope');
  await panel.getByLabel('Card title').selectOption('1');
  assert.equal(await panel.locator('.summary-expression').textContent(),'=Products[#Entities].SetEntityText(Products[Category])');
  assert.equal(await panel.locator('.card-preview span').first().textContent(),'Tack');
  await panel.getByLabel('Card title').selectOption('0');
  await panel.getByLabel('Units sold').check();
  await panel.getByLabel('Gross profit').check();
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-record-new.png'});
  await click('Create sheet');
  const inspect=()=>run(()=>[current().name,raw(0,1),raw(2,1),valueAt(0,1),valueAt(0,7),valueAt(2,1),valueAt(2,7),
    model.getCellArrayStructure(book.index,2,1).DynamicAnchor,model.results[book.index].cells.size]);
  const sample=['Products cards','=Products[#Entities]','=$A$2#.Price','Saddle pad','Hoof pick','$68','$12',[1,7],40];
  assert.deepEqual(await inspect(),sample);
  assert.equal(await p.locator('.record-badge').count(),7);
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-product-cards.png'});
  await run(()=>{switchTo(2);writeCells(()=>set(2,0,'Retail price'));switchTo(3)});
  const renamed=sample.slice();renamed[2]='=$A$2#.[Retail price]';
  assert.deepEqual(await inspect(),renamed);
  assert.equal(await run(()=>valueAt(2,0)),'Retail price');
  await run(()=>{switchTo(2);writeCells(()=>set(2,1,'78.5'));switchTo(3)});
  assert.equal(await run(()=>valueAt(2,1)),'$79');
  await run(()=>loadBook(fromExcel(excelBytes(),'Restored')));
  assert.deepEqual(await run(()=>{switchTo(3);return [valueAt(0,1),valueAt(2,1),raw(2,1)]}),['Saddle pad','$79',renamed[2]]);
  await run(()=>{switchTo(2);writeCells(()=>{set(0,8,'Hay');set(1,8,'Feed');set(2,8,'12');set(3,8,'6')});switchTo(3)});
  assert.deepEqual(await run(()=>[model.getCellArrayStructure(3,2,1).DynamicAnchor,valueAt(0,8),model.getCell(3,9,3).text]),[[1,8],'Hay','12']);
  await run(()=>{loadBook(tackRoomWorkbook());switchTo(2)});
  await go('A2');await menu('Data','Row cards…');
  await panel.getByLabel('Card title').selectOption('1');
  await click('Create sheet');
  assert.deepEqual(await run(()=>[raw(0,1),valueAt(0,1),valueAt(0,7),model.getCell(3,2,1).rich.table]),
    ['=Products[#Entities].SetEntityText(Products[Category])','Tack','Care','PRODUCTS']);
  await press('Control+z');assert.equal(await run(()=>book.sheets.length),3);
  if(process.argv.includes('--write')){
    const dir=resolve(__dirname,'../../release');mkdirSync(dir,{recursive:true});
    const file=join(dir,'Khartoum-Product-Cards.html');
    const source=await run(async()=>{
      loadBook(tackRoomWorkbook());switchTo(2);
      add(rowCardSheet(current().tables[0],0,[1,2,4,5]));select(0,1);
      return toBase64(new Uint8Array(await portableFile().arrayBuffer()));
    });
    writeFileSync(file,Buffer.from(source,'base64'));
    const tab=await browser.newPage({offline:true,viewport:{width:1180,height:736}});
    const failures=[];
    tab.on('pageerror',e=>failures.push(e.message));
    tab.on('request',req=>{if(/^https?:/i.test(req.url()))failures.push(req.url())});
    await tab.goto(pathToFileURL(file).href);
    await tab.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
    assert.equal(await tab.evaluate(()=>current().name),'Products cards');
    await tab.click('#cell-A2 .record-badge');
    await tab.locator('.record-panel').getByRole('button',{name:'Cost',exact:true}).click();
    await tab.getByLabel('Extract from all rows').check();
    if(process.env.SHOTS)await tab.screenshot({path:'/tmp/kh-card-deck.png'});
    await tab.locator('.record-panel .primary').click();
    assert.deepEqual(await tab.evaluate(()=>[valueAt(5,1),valueAt(5,7)]),['$37','$5']);
    await tab.close();assert.deepEqual(failures,[]);
  }
});
