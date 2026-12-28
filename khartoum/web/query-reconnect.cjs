'use strict';
const fs=require('node:fs'),path=require('node:path');
const {unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Review file inputs, compare saved Excel outputs, reconnect on approval and undo',async({p,run,assert,menu,openFile,exportFile,press})=>{
  const network=[];p.on('request',req=>{if(/^https?:/i.test(req.url()))network.push(req.url())});
  const fixture=await run(async()=>{
    const rows=[['Seat','Units'],['North','2'],['Balcony','3'],['South','9']];
    loadBook({name:'Original',index:0,sheets:[sheet('Office',[rows[0],['South','4']])]});
    const other=toBase64(excelBytes());
    loadBook({name:'Tickets',index:0,sheets:[sheet('Box',rows)]});
    createTable([0,0,1,3],'Sales');
    const plan={source:{kind:'range',ref:'Sales[#All]'},steps:[]};
    addQueryTable(transformResult(await transformationSession().run(plan)),plan,'Admissions');
    const entries=powerQueryCandidates(),config=powerQueryExport(entries,new Set(entries));
    const csv='Csv.Document(File.Contents("C:\\PrivateFolder\\North.csv"),[Delimiter=",", Columns=2, Encoding=1252, QuoteStyle=QuoteStyle.None])';
    config.section=[
      'section Section1;',
      'shared Foyer = let Data = '+csv+', H = Table.PromoteHeaders(Data, [PromoteAllScalars=true]) in Table.TransformColumnTypes(H,{{"Seat",type text},{"Units",Int64.Type}});',
      'shared Lobby = let File=Excel.Workbook(File.Contents("/PrivateFolder/South.xlsx"),null,true), S=File{[Item="Office",Kind="Sheet"]}[Data] in Table.PromoteHeaders(S,[PromoteAllScalars=true]);',
      'shared Admissions = Table.Combine({Foyer,Lobby});',
      'shared Remote = Csv.Document(Web.Contents("https://untrusted.invalid/a.csv"));',
      'shared Nested = Table.Combine({Remote,Foyer});',
      'shared Invalid = Table.Sort('+csv+',UnknownCall());'
    ].join('\n');
    const source=toBase64(excelBytes(false,new Set(),false,config));
    return {source,other};
  });
  const other=Buffer.from(fixture.other,'base64'),source=Buffer.from(fixture.source,'base64');
  const state=()=>run(()=>{
    const pending=pendingQueryFiles.get(book);
    return [pending?.waiting.length||0,book.transforms?.length||0,queryTableLinks().length,
      model.getCell(1,4,2).text,JSON.stringify([book,pending]).includes('PrivateFolder')];
  });
  const initial=[3,0,0,'9',false],attached=[0,3,1,'9',false];
  await openFile('Imported.xlsx',source);await p.waitForFunction(()=>book.name==='Imported');
  assert.deepEqual(await state(),initial);
  assert(await run(()=>book.importWarnings.some(t=>t.includes('3 Power Query definitions need unsupported'))));
  const dialog=p.locator('.query-reconnect[open]'),manager=p.locator('.query-manager[open]');
  const button=(el,name)=>el.getByRole('button',{name,exact:true});
  const click=name=>button(dialog,name).click();
  const box=name=>dialog.getByRole('checkbox',{name,exact:true});
  const shot=async label=>{
    if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:path.join(process.env.AUDIT_OUT,'reconnect-'+label+'.png')});
  };
  const pick=(name,filename,buffer)=>dialog.getByLabel('Choose file for '+name,{exact:true})
    .setInputFiles({name:filename,mimeType:'application/octet-stream',buffer});
  const files=async()=>{
    await pick('North.csv','New.csv',Buffer.from('Seat,Units\r\n"North, Ren\xe9e",2\r\n=2+3,\r\n','latin1'));
    await pick('South.xlsx','Local.xlsx',other);
  };
  const open=async()=>{
    await menu('Data','Queries & Connections…');await button(manager,'Reconnect files…').click();
    await dialog.waitFor();
  };
  const review=async()=>{await click('Preview results');await button(dialog,'Connect queries').waitFor()};
  await open();await click('Clear');
  assert(await button(dialog,'Preview results').isDisabled());
  await box('Admissions').check();
  assert(await box('Foyer').isDisabled()&&await box('Lobby').isChecked());
  await click('Preview results');await dialog.getByText(/Choose a file for each/).waitFor();
  await files();await shot('choose');
  await review();
  assert.equal(await dialog.locator('.reconnect-counts strong').allTextContents().then(a=>a.join('/')),'3/1/4');
  assert(!await box('Link Admissions').isChecked());
  await dialog.getByText('Compare saved and proposed values').click();
  await dialog.getByText('“North, Renée”').waitFor();await shot('compare');
  assert.deepEqual(await state(),initial);
  await click('Back');await review();
  await click('Cancel');await button(manager,'Cancel').click();assert.deepEqual(await state(),initial);
  await open();await files();await review();await box('Link Admissions').check();
  await click('Connect queries');await dialog.waitFor({state:'detached'});
  assert.deepEqual(await state(),attached);
  await press('Control+z');assert.deepEqual(await state(),initial);
  await press('Control+y');assert.deepEqual(await state(),attached);
  const flat=unzipSync(await exportFile('Excel workbook (.xlsx)'));
  assert(!flat['xl/connections.xml']);
  const exported=Object.keys(flat).filter(p=>p.endsWith('.xml')).map(p=>strFromU8(flat[p])).join('');
  assert.doesNotMatch(exported,/PrivateFolder|New\.csv|Local\.xlsx|Renée|fileRequest|File\.Contents/);
  await run(()=>refreshQueries(book.sheets));
  const refreshed=await run(()=>[model.getCell(1,2,1).text,model.getCell(1,3,1).text,model.getCell(1,3,1).type,
    model.getCell(1,3,2)?.type||0,model.getCell(1,4,2).text]);
  assert.deepEqual(refreshed,['North, Renée','=2+3',2,0,'4']);
  await press('Control+z');assert.deepEqual(await state(),attached);
  await press('Control+y');
  const edited=await run(async()=>{
    const inputs=fileQueryInputs();
    const names=createQueryInputTables(inputs.map((e,i)=>({...e,name:'Origin'+i})));
    const choices=powerQueryCandidates(),config=powerQueryExport(choices,new Set(choices));
    const bytes=excelBytes(false,new Set(),false,config);
    return {names,program:config.section,output:toBase64(bytes)};
  });
  assert.equal(edited.names.length,2);assert.doesNotMatch(edited.program,/Contents|PrivateFolder|\.csv|\.xlsx/);
  assert.match(edited.program,/Table\.Combine/);
  const bytes=Buffer.from(edited.output,'base64');
  if(process.env.AUDIT_OUT)fs.writeFileSync(path.join(process.env.AUDIT_OUT,'Reconnected.xlsx'),bytes);
  await openFile('Reconnected.xlsx',bytes);await p.waitForFunction(()=>book.name==='Reconnected');
  assert.deepEqual(await state(),[0,3,1,'4',false]);
  await run(async()=>{
    const hit=tableByName('Origin0');
    change(()=>put(book.sheets[hit.i],1,2,'12'));
    await refreshQueries(book.sheets);
  });
  assert.equal(await run(()=>model.getCell(1,2,2).text),'12');
  assert.deepEqual(network,[]);
},{offline:true});
