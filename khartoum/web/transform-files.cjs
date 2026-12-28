'use strict';
const fs=require('node:fs'),os=require('node:os'),path=require('node:path');
const Excel=require('exceljs'),{unzipSync,strFromU8}=require('fflate');
const upload=(name,buffer)=>({name,mimeType:'application/octet-stream',buffer:Buffer.from(buffer)});
async function sales(name,{reversed=false,mac=false,missing=false,more=false}={}){
  const src=new Excel.Workbook();src.properties.date1904=mac;
  const s=src.addWorksheet('Sales data');
  const columns=['Item','Qty','Price','Day','Paid'];
  const values=[
    ['=1+2',2,12.5,new Date('2026-05-02T00:00:00Z'),true],
    ['0007',3,7.5,new Date('2026-05-03T00:00:00Z'),false],
    ...more?[['Box',8,10,new Date('2026-05-04T00:00:00Z'),true]]:[]
  ];
  const arrange=items=>reversed?[items[0],items[2],items[1],items[3],items[4]]:items;
  s.addTable({name:missing?'OtherTable':'Orders',ref:'B4',totalsRow:true,
    columns:arrange(columns).map(name=>({name,totalsRowFunction:name==='Qty'?'sum':'none'})),
    rows:values.map(arrange)});
  s.getCell('A1').value='outside the selection';s.getCell('G5').value={formula:'C5*D5',result:9999};
  s.getCell('H5').value={formula:'1/0',result:{error:'#DIV/0!'}};
  s.getCell('I5').value=.75;s.getCell('I5').numFmt='hh:mm';
  s.getCell('J5').value=new Date('2026-05-02T15:35:42.725Z');
  s.getCell('J5').numFmt='yyyy-mm-dd hh:mm:ss.000';
  s.getCell('K5').value=1.5;s.getCell('K5').numFmt='[h]:mm:ss';
  s.getRow(6).hidden=true;
  src.definedNames.add("'Sales data'!$B$4:$D$6",'TicketRows');
  const hidden=src.addWorksheet('Confidential');hidden.state='hidden';hidden.getCell('A1').value='unused secret';
  return upload(name,await src.xlsx.writeBuffer());
}
require('./harness.cjs')('Workbook navigator and local Combine Files with typed, replaceable snapshots',
async({p,run,assert,menu,press,exportFile,openFile})=>{
  const editor=p.locator('.transform-editor[open]'),nav=p.locator('.query-navigator[open]'),settings=p.locator('.query-settings[open]');
  const input=(name,root=nav)=>root.getByLabel(name,{exact:true});
  const button=(root,name)=>root.getByRole('button',{name,exact:true});
  const use=button(nav,'Use source'),sample=nav.locator('.file-sample'),issue=nav.locator('.problem');
  const rows=()=>sample.locator('tbody tr').evaluateAll(rows=>rows.map(row=>[...row.cells].map(c=>c.textContent)));
  const wait=async()=>{
    await p.waitForFunction(()=>{
      const root=document.querySelector('.query-navigator[open]');
      return root&&(!root.querySelector('.primary').disabled||root.querySelector('.problem').textContent);
    });
    assert.equal(await issue.innerText(),'');
    assert.equal(await use.isEnabled(),true);
  };
  const ready=async(step=0)=>{
    await p.waitForFunction(index=>{
      const e=document.querySelector('.transform-editor[open]');
      return e?.querySelector('.query-result[aria-busy=false]')&&e.querySelector('.query-stage.current-step button')?.ariaLabel.startsWith('Preview '+index+' ');
    },step);
    assert.equal(await editor.locator('.problem').innerText(),'');
  };
  const shot=async name=>{
    if(process.env.AUDIT_OUT&&process.env.SHOTS)await p.screenshot({path:process.env.AUDIT_OUT+'/files-'+name+'.png'});
  };
  const http=[];p.on('request',r=>{if(/^https?:/i.test(r.url()))http.push(r.url())});
  await run(()=>loadBook({name:'Box Office',index:0,sheets:[sheet('Control',[['200','=A1+1']])]}));
  const a=await sales('May.xlsx'),b=await sales('June.xlsx',{reversed:true,mac:true}),bad=await sales('July.xlsx',{missing:true});
  await menu('Data','From Excel workbook…');
  await input('Choose workbook').setInputFiles(a);await wait();
  await shot('workbook');
  assert.deepEqual(await input('Workbook item').locator('option').allTextContents(),
    ['Table · Orders · Sales data','Name · TicketRows · Sales data','Sheet · Sales data']);
  const expected=[['=1+2','2','12.5','2026-05-02','TRUE'],['0007','3','7.5','2026-05-03','FALSE']];
  assert.deepEqual(await rows(),expected);
  assert.match(await nav.locator('.file-import-log').textContent(),/Includes hidden data/);
  await input('Workbook item').selectOption('1');await wait();
  assert.deepEqual(await rows(),expected.map(r=>r.slice(0,3)));
  await input('Workbook item').selectOption('2');await wait();
  await input('Use first row as headers').uncheck();
  await input('Worksheet range').fill('G5:K5');await wait();
  assert.deepEqual(await rows(),[['25','#DIV/0!','18:00:00','2026-05-02 15:35:42.725','36:00:00']]);
  await use.click();await nav.waitFor({state:'detached'});await ready();
  assert.equal(await run(()=>valueAt(1,0)),'201');
  await input('Query name',editor).fill('Time log');await button(editor,'Load').click();
  await p.waitForFunction(()=>current().name==='Time log');
  const checkStamps=async()=>{
    const [cost,err,time,date,duration]=await run(()=>seq(5).map(x=>valueAt(x,1)));
    assert.deepEqual([cost,err,time,duration],['25','#DIV/0!','0.75','1.5']);
    assert(Math.abs(+date-(Date.parse('2026-05-02T15:35:42.725Z')/86400000+25569))<1e-10,date);
    assert.equal(await run(()=>sheetCellStyle(current(),3,1).numFmt),'yyyy-mm-dd hh:mm:ss.000');
  };
  await checkStamps();await run(()=>refreshQueries(book.sheets));await checkStamps();
  await run(()=>switchTo(0));
  await menu('Data','Combine files…');await input('Choose files').setInputFiles([a,b,bad]);
  await nav.getByText(/Missing table/).waitFor();
  assert(await use.isDisabled());
  await input('Skip files with errors').check();await wait();
  await shot('combined');
  assert.deepEqual(await rows(),[a,b].flatMap(f=>expected.map(r=>[f.name,...r])));
  await input('Sample workbook').selectOption('1');await wait();
  assert.deepEqual((await rows())[0],['May.xlsx','=1+2','12.5','2','2026-05-02','TRUE']);
  await input('Sample workbook').selectOption('0');await wait();
  assert.match(await nav.locator('.file-import-status').textContent(),/2 of 3 files.*4 rows.*1 skipped/);
  await p.setViewportSize({width:390,height:844});await shot('phone');
  assert(await nav.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  await p.setViewportSize({width:1320,height:884});
  await use.click();await nav.waitFor({state:'detached'});await ready();
  await input('Add column',editor).selectOption('formula');
  await input('New column',settings).fill('Gross');await input('Column formula',settings).fill('=[@Qty]*[@Price]');
  await button(settings,'Add step').click();await ready(1);
  await input('Query name',editor).fill('Ticket sales');await button(editor,'Load').click();
  await p.waitForFunction(()=>current().name==='Ticket sales');
  const result=()=>run(()=>[current().query.height,raw(1,1),valueAt(1,2),valueAt(6,1),valueAt(6,4),valueAt(6,5),valueAt(4,1)===valueAt(4,3)]);
  const original=[5,"'=1+2",'0007','25','22.5','',true];
  assert.deepEqual(await result(),original);
  const saved=await run(()=>serializeBook());
  for(const text of ['outside the selection','unused secret','July.xlsx','file:///'])assert(!saved.includes(text));
  await run(()=>loadBook({name:'New',index:0,sheets:[sheet('Empty')]}));
  await openFile('Sales.khartoum',Buffer.from(saved));await p.waitForFunction(()=>current().query?.height===5);
  await run(()=>refreshQueries(book.sheets));assert.deepEqual(await result(),original);
  await menu('Data','Edit transformation…');await ready(1);
  await button(editor,'Change source').click();
  assert.equal(await input('Source type').inputValue(),'combine');
  await input('Choose files').setInputFiles([bad]);await nav.getByText(/previous item is missing/).waitFor();
  assert(await use.isDisabled());
  await input('Choose files').setInputFiles([a,await sales('June.xlsx',{mac:true,reversed:true,more:true})]);await wait();
  await use.click();await nav.waitFor({state:'detached'});await ready(1);
  await button(editor,'Update sheet').click();await editor.waitFor({state:'detached'});
  assert.deepEqual(await result(),[6,"'=1+2",'0007','25','22.5','80',true]);
  await press('Control+z');assert.deepEqual(await result(),original);
  await press('Control+y');assert.equal((await result())[5],'80');
  await shot('output');
  const file=await exportFile('Excel workbook (.xlsx)');
  const xml=Object.values(unzipSync(file)).map(strFromU8Safe).join('');
  function strFromU8Safe(bytes){try{return strFromU8(bytes)}catch{return ''}}
  assert(!xml.includes('unused secret')&&!xml.includes('outside the selection')&&!xml.includes('file:///'));
  assert(!xml.includes('<f>1+2</f>'));
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Combined.xlsx',file);
  await openFile('Combined.xlsx',file);await p.waitForFunction(()=>book.name==='Combined');
  await run(()=>switchTo(1));await checkStamps();
  await run(()=>switchTo(2));
  assert.deepEqual(await run(()=>[valueAt(1,1),valueAt(1,2),valueAt(6,5),!!current().query]),['=1+2','0007','80',false]);
  // An actual folder selection exercises relative paths, subfolders,
  // Excel lockfiles, mixed extensions, quoted fields and a schema change.
  const folder=fs.mkdtempSync(path.join(os.tmpdir(),'khartoum-import-'));
  try{
    fs.mkdirSync(path.join(folder,'branch'));
    fs.writeFileSync(path.join(folder,'1.csv'),'Source.Name,ID,Seats\n"May, Tue",0007,4\n');
    fs.writeFileSync(path.join(folder,'~$book.xlsx'),bad.buffer);
    fs.writeFileSync(path.join(folder,'2.json'),'[{"ID":"012","Seats":5,"Pass":false}]');
    fs.writeFileSync(path.join(folder,'3.json'),'[{"Pass":true,"Seats":6,"ID":"=1+3"}]');
    fs.writeFileSync(path.join(folder,'branch','4.tsv'),Buffer.from('\uFEFFID\tSeats\tNote\n0999\t8\t=7*8\n','utf16le'));
    fs.writeFileSync(path.join(folder,'note.md'),'excluded');
    await menu('Data','Combine files…');await input('Pick from').selectOption('Folder');
    await input('Choose folder').setInputFiles(folder);
    await input('Files to include').selectOption('csv');
    await nav.getByText(/Missing column/).waitFor();
    assert(await use.isDisabled());
    assert.deepEqual(await input('Files to include').locator('option').allTextContents().then(v=>v.sort()),
      ['Delimited text · 2','JSON records · 2']);
    await input('Allow different columns').check();await wait();
    assert.deepEqual(await sample.locator('thead th').allTextContents(),['Source.Name.2','Source.Name','ID','Seats','Note']);
    assert.deepEqual(await rows(),[['1.csv','May, Tue','0007','4','null'],['4.tsv','null','0999','8','=7*8']]);
    await shot('folder');
    await input('Files to include').selectOption('json');await wait();
    assert.deepEqual(await rows(),[['2.json','012','5','FALSE'],['3.json','=1+3','6','TRUE']]);
    await input('Include source filename').uncheck();await wait();
    assert.deepEqual(await rows(),[['012','5','FALSE'],['=1+3','6','TRUE']]);
    await use.click();await nav.waitFor({state:'detached'});await ready();
    await input('Query name',editor).fill('JSON orders');await button(editor,'Load').click();
    await p.waitForFunction(()=>current().name==='JSON orders');
    assert.deepEqual(await run(()=>[raw(0,2),valueAt(0,1),valueAt(1,1),valueAt(2,2)]),["'=1+3",'012','5','TRUE']);
    const bookText=await run(()=>serializeBook());
    for(const note of [path.basename(folder),'2.json','3.json','4.tsv','~$book.xlsx','excluded'])assert(!bookText.includes(note),note);
  }finally{fs.rmSync(folder,{recursive:true,force:true})}
  assert.deepEqual(http,[]);
});
