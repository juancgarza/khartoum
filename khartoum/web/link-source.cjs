'use strict';
const fs=require('node:fs'),Excel=require('exceljs'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Selected-file links, safe refresh, tables, isolation, rollback and Excel',
async({p,run,assert,go,menu,press,exportFile,openFile})=>{
  await p.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
  const traffic=[];p.on('request',r=>{if(/^https?:/i.test(r.url()))traffic.push(r.url())});
  const make=async(n,extra=false)=>{
    const src=new Excel.Workbook(),s=src.addWorksheet('Sales');
    s.addRow(['Public','Qty','Gross','Unrelated']);
    s.addRow(['=1+2',n,{formula:'B2*7',result:999},'private details']);
    s.addRow(['001',4,n===1?undefined:8,'do not import']);
    s.addRow(['None',10,5,'confidential']);
    s.getCell('F1').value='unselected info';
    const t=src.addWorksheet('Activity');
    t.addTable({name:'Orders',ref:'C2',columns:[{name:'Qty'},{name:'Price'}],rows:[[n,5],[3,4],...extra?[[6,2]]:[],...extra===2?[[11,9]]:[]]});
    t.getCell('B5').value='keep outside';
    const u=src.addWorksheet('Other');u.addRow(['other source',123]);
    return Buffer.from(await src.xlsx.writeBuffer());
  };
  const first=await make(2),second=await make(1,true);
  const button=(root,name)=>root.getByRole('button',{name,exact:true});
  const list=p.getByRole('dialog',{name:'Workbook links',exact:true}),form=p.locator('.file-link-dialog[open]');
  const submit=form.locator('.primary'),info=form.locator('.problem'),check=form.getByRole('checkbox');
  const selection=form.getByLabel('Source sheet or table');
  const upload=async(buffer,name='do-not-save.xlsx')=>{
    await form.getByLabel('Source file').setInputFiles({name,mimeType:'application/octet-stream',buffer});
    await form.locator('.file-link-preview,.problem:not(:empty)').first().waitFor();
  };
  const open=()=>menu('Data','Workbook links…');
  const shot=async name=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/link-'+name+'.png'})};
  const prepare=async name=>{
    await open();await button(list,name).first().click();
    await form.waitFor();
  };
  const apply=async()=>{
    assert.equal(await info.textContent(),'');
    await submit.click();await form.waitFor({state:'detached',timeout:4500});
  };
  await run(()=>loadBook({name:'Report',index:0,sheets:[sheet('Quarter',[
    ['=SUM([1]Sales!C2:C3)','=[1]Sales!A2','=[1]Sales!A3'],['=SUM([1]!Orders[Qty])','="[1]Sales!C4"']
  ])]}));
  const totals=()=>run(()=>[valueAt(0,0),valueAt(1,0),valueAt(2,0),valueAt(0,1),valueAt(1,1)]);
  const original=await totals();
  await prepare('Choose workbook…');await upload(first);assert.equal(await info.textContent(),'');
  assert.deepEqual(await totals(),original);
  assert.equal(await selection.inputValue(),'0');
  assert.match(await form.textContent(),/C2/);assert.doesNotMatch(await form.textContent(),/private details|unselected info|keep outside/);
  await shot('range');await apply();
  const linked=await totals();
  assert.deepEqual(linked.slice(0,3),['22','=1+2','001']);
  assert.equal(linked.at(-1),'[1]Sales!C4');
  const state=()=>run(()=>[book.sheets.length,book.sheets[1]?.name,model.getCellType(1,2,1),model.getCell(1,4,3)?.text??'',
    book.sheets[1]?.rows[1][2],workbookLinkGroups().length]);
  assert.deepEqual(await state(),[2,'Linked Sales',2,'','14',1]);
  const noLeak=()=>run(()=>[serializeBook(),...Object.values(unpackWorkbook(excelBytes())).map(b=>new TextDecoder().decode(b))]
    .some(v=>/do-not-save|other source|private details|unselected info|confidential|keep outside|B2\*7/.test(v)));
  assert.equal(await noLeak(),false);
  await press('Control+z');assert.deepEqual(await totals(),original);
  await press('Control+y');assert.deepEqual(await totals(),linked);
  await prepare('Choose workbook…');await upload(first);
  assert.match(await selection.locator(':checked').textContent(),/Table · Orders/);await apply();
  assert.equal((await totals())[3],'5');
  const xlsx=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/WorkbookLinks.xlsx',xlsx);
  const xml=unzipSync(xlsx);
  assert.match(strFromU8(xml['xl/worksheets/sheet2.xml']),/urn:khartoum:workbook-source:1/);
  assert(!Object.keys(xml).some(k=>k.startsWith('xl/externalLinks')));
  const plain=unzipSync(await exportFile('Excel values only (.xlsx)'));
  assert(!strFromU8(plain['xl/worksheets/sheet2.xml']).includes('workbook-source'));
  await openFile('Check.xlsx',xlsx);await p.waitForFunction(()=>book.name==='Check');
  assert.equal((await totals())[0],'22');
  assert.deepEqual(await run(()=>book.sheets.slice(1).map(s=>s.workbookSource.sheet)),['Sales','Activity']);
  await prepare('Refresh…');await upload(second);await shot('refresh');
  assert.equal(await check.isVisible(),false);assert.equal((await totals())[0],'22');
  assert.match(await form.innerText(),/Blank/);
  await apply();assert.equal((await totals())[0],'7');await press('Control+z');assert.equal((await totals())[0],'22');
  await press('Control+y');await open();
  await button(list,'Refresh…').last().click();await upload(second);
  assert.equal(await check.isVisible(),false);await apply();
  assert.equal((await totals())[3],'10');
  assert.equal(await noLeak(),false);
  // A growth must never replace a bystander's data. A previously
  // approved refresh cannot be replayed after a local value changed.
  await run(()=>{switchTo(2);writeCells(()=>set(2,5,'occupied'))});
  await open();await button(list,'Refresh…').last().click();
  await upload(await make(1,2));
  assert.equal(await submit.isDisabled(),true);
  assert.match(await info.textContent(),/make room/);await press('Escape');
  assert.deepEqual(await run(()=>[valueAt(2,5),current().tables[0].range]),['occupied',[2,1,3,4]]);
  await press('Control+z');
  await run(()=>switchTo(1));await prepare('Refresh…');await upload(first);
  await run(()=>writeCells(()=>set(2,1,'100')));await submit.click();
  assert.match(await info.textContent(),/changed/);await press('Escape');
  assert.equal(await run(()=>valueAt(2,1)),'100');
  await prepare('Refresh…');await upload(first);
  assert.equal(await submit.isDisabled(),true);assert.match(await form.textContent(),/may have been edited/);
  await check.check();await apply();assert.equal(await run(()=>valueAt(2,1)),'14');
  await press('Control+z');assert.equal(await run(()=>valueAt(2,1)),'100');
  await open();await button(list,'Break link…').first().click();
  await button(p.getByRole('dialog',{name:'Break workbook link'}),'Break link').click();
  assert.deepEqual(await run(()=>[valueAt(2,1),!!current().workbookSource]),['100',false]);
  await press('Control+z');assert(await run(()=>!!current().workbookSource));
  // No source code via file formulas, macro strings, hidden values or source
  // connection settings. The different 1904 calendar shifts dates only.
  const source=Buffer.from(JSON.stringify({name:'External',index:0,date1904:true,
    sheets:[{name:'Dates',rows:[['1','0.5','TRUE'],['=1/0','2','+SUM(B2,2)'],['001','33','22']],
      hiddenRows:[1],styles:{A1:{format:'date'},B1:{format:'time'}}}],
    macros:[{name:'OnOpen',source:'TEXT A1 "unexpected macro"'}]}));
  await prepare('New link…');await upload(source,'Selected.khartoum');
  const address=form.getByLabel('Source range',{exact:true});
  await address.fill('A1:C2');
  await p.setViewportSize({width:390,height:844});
  await form.locator('.file-link-preview').waitFor();await shot('phone');
  assert(await form.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  assert.match(await form.textContent(),/hidden or filtered/);
  assert.match(await form.textContent(),/error values/);
  assert.equal(await submit.isDisabled(),true);
  await check.check();await apply();
  assert.deepEqual(await run(()=>[current().name,...[valueAt(0,0),valueAt(1,0),valueAt(2,0),valueAt(0,1),valueAt(2,1),valueAt(0,2)],
    current().styles.A1.format,current().styles.B1.format,serializeBook().includes('unexpected macro')]),
    ['Linked Dates','1463','0.5','TRUE','#DIV/0!','4','','date','time',false]);
  await p.setViewportSize({width:1200,height:850});
  await prepare('New link…');await upload(Buffer.from('{"bad":3}'),'Broken.khartoum');
  assert(await submit.isDisabled());await press('Escape');
  assert.equal(await run(()=>current().name),'Linked Dates');
  await open();await shot('list');await press('Escape');
  const copies=await run(async()=>{
    const copy=openPortableFile(await portableFile({queries:false}).text());
    const full=openPortableFile(await portableFile().text());
    return [copy.sheets.filter(s=>s.workbookSource).length,full.sheets.filter(s=>s.workbookSource).length,
      copy.sheets[1].rows[1][2],inspectExcelExport().report.counts.find(row=>row[0]==='Workbook refresh links')];
  });
  assert.deepEqual(copies,[0,3,'100',['Workbook refresh links',3,3]]);
  // Insert a row and two columns before the linked block. The external
  // coordinates stay fixed while both the values and local references move.
  await openFile('Shift.xlsx',xlsx);await p.waitForFunction(()=>book.name==='Shift');
  const shift=await run(()=>{
    switchTo(1);select(0,0);shiftGrid('row',false);shiftGrid('column',false,2);
    const currentSource=()=>current().workbookSource;
    const before=serializeBook();
    let blocked;
    try{select(0,3);shiftGrid('row',false)}catch(e){blocked=e.message}
    const preserved=before===serializeBook();
    loadBook(fromExcel(excelBytes(),'Returned'));
    return [blocked,preserved,currentSource().offset,currentSource().areas,originalLinkAreas(currentSource()),valueAt(4,2)];
  });
  assert.match(shift[0],/split the linked cells/);assert.equal(shift[1],true);
  assert.deepEqual(shift[2],[2,1]);
  assert.deepEqual(shift[3].map(area=>area.map((v,j)=>v-(j%2?1:2))),shift[4]);
  assert.equal(shift[5],'14');
  await prepare('Refresh…');await upload(second);
  assert.equal(await check.isVisible(),false);await apply();
  assert.deepEqual(await run(()=>[valueAt(4,2),valueAt(4,3),model.getCell(0,1,1).text]),['7','','7']);
  await run(()=>{current().protection={sheet:true}});
  await prepare('Refresh…');await upload(second);
  assert.match(await info.textContent(),/protect/i);assert(await submit.isDisabled());
  await press('Escape');assert.deepEqual(traffic,[]);
},{offline:true});
