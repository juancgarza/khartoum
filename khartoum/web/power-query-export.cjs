'use strict';
const fs=require('node:fs'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Opt-in Excel Power Query files, source limits, linked rows and dependency selection',
async({p,run,menu,click,assert,exportFile,openFile})=>{
  const requests=[];
  p.on('request',req=>{if(/^https?:/i.test(req.url()))requests.push(req.url())});
  const original=await run(async()=>{
    const s=sheet('Stock',[['Item','Price'],['Corn','5'],['Oats','6'],['Rye','3']]);
    const limit=sheet('Minimum price',[['Min'],['4']]);
    loadBook({name:'Grain',index:0,sheets:[s,limit]});createTable([0,0,1,3],'StockList');
    const sales={source:{kind:'range',ref:'StockList[#All]'},steps:[]};
    const ref=name=>({kind:'connection',name});
    const report={source:ref('March prices'),steps:[
      {op:'parameter',fields:['Price'],args:['Min'],mode:'ge',other:{kind:'sheet',ref:"'Minimum price'!$A$1",header:true},count:0}
    ]};
    saveTransform('March prices',sales);
    addQueryTable(transformResult(await transformationSession().run(report)),report,'Premium');
    const series={source:{kind:'series',name:'Date',series:'dates',start:45350,count:3,delta:1},steps:[
      {op:'date',mode:'MonthName',fields:['Date'],labels:['Month']}
    ]};
    addQuerySheet(transformResult(await transformationSession().run(series)),{source:'transform',plan:series},'Diario');
    saveTransform('Local only',{source:{kind:'local',sql:"SELECT 'private-query-marker'"},steps:[]});
    saveTransform('Not available',{source:ref('Local only'),steps:[]});
    saveTransform('Archive',{source:{kind:'file',name:'input.csv',frame:{columns:['X'],cells:['sprivate-file-marker']}},steps:[]});
    saveTransform('Bad; Location=x',sales);
    saveTransform('Test bracket ]',sales);
    return serializeBook();
  });
  const standard=unzipSync(await exportFile('Excel workbook (.xlsx)'));
  assert.equal(standard['xl/connections.xml'],undefined);
  const dialog=p.getByRole('dialog',{name:'Excel with Power Query',exact:true});
  const enter=async()=>{await p.click('#export');await click('Excel with Power Query…');await dialog.waitFor()};
  const select=name=>dialog.getByRole('checkbox',{name,exact:true});
  const button=name=>dialog.getByRole('button',{name,exact:true});
  const summary=()=>dialog.locator('.power-counts').textContent();
  const shot=async n=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-export-pq-'+n+'.png'})};
  const download=async()=>{
    const promise=p.waitForEvent('download');
    await button('Download XLSX').click();
    const file=await promise;
    return fs.readFileSync(await file.path());
  };
  await enter();await shot('start');
  assert.equal(await summary(),'3 of 8 queries · 2 result tables · 1 fixed range');
  for(const name of ['Local only','Not available','Archive','Bad; Location=x','Test bracket ]'])assert(await select(name).isDisabled());
  await select('March prices').click();
  assert(await select('March prices').isChecked());assert(await select('March prices').isDisabled());
  await select('Diario').uncheck();await select('Premium').uncheck();
  assert(await button('Download XLSX').isDisabled());
  await select('Premium').check();
  assert.equal(await summary(),'2 of 8 queries · 1 result table · 1 fixed range');
  await dialog.locator('summary').click();
  const code=await dialog.getByLabel('Generated M section').inputValue();
  assert.match(code,/shared #"March prices" = let/);assert.match(code,/QueryInput1/);
  assert.doesNotMatch(code,/Diario|private-|Sql\.|File\.|Bad;|Archive/);
  const subset=unzipSync(await download());
  assert.equal(Object.keys(subset).filter(k=>/^xl\/queryTables\/queryTable/.test(k)).length,1);
  assert.equal(await run(()=>serializeBook()),original);
  await enter();
  const file=await download();
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/QueryExport.xlsx',file);
  const parts=unzipSync(file),all=Object.keys(parts);
  const count=(str,re)=>(str.match(re)||[]).length;
  const connections=strFromU8(parts['xl/connections.xml']);
  assert.equal(count(connections,/<connection /g),3);assert.equal(count(connections,/refreshOnLoad="0"/g),3);
  assert.equal(count(connections,/Provider=Microsoft.Mashup.OleDb.1;Data Source=\$Workbook\$;Location=/g),3);
  assert.equal(count(connections,/savePassword="0"/g),3);
  assert(all.every(k=>!strFromU8(parts[k]).includes('private-')));
  assert(!all.some(k=>k.includes('externalLink')));
  const xml=new TextDecoder('utf-16le').decode(parts['customXml/item1.xml']);
  const raw=Buffer.from(xml.match(/<DataMashup [^>]*>([^<]+)<\/DataMashup>/)[1],'base64');
  const body=unzipSync(raw.subarray(8,8+raw.readUInt32LE(4)));
  const document=strFromU8(body['Formulas/Section1.m']);
  assert.match(document,/^section Section1;/);assert.match(document,/List\.Dates/);
  assert.doesNotMatch(document,/private-|Sql\.|File\.|Web\.|Location=|Archive|Expression\.Evaluate/);
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/QueryExport.pq',document);
  const tables=all.filter(k=>/^xl\/queryTables\/queryTable/.test(k));
  assert.equal(tables.length,2);
  for(const part of tables){
    const text=strFromU8(parts[part]);
    assert.match(text,/refreshOnLoad="0"/);assert.match(text,/nextId="3"/);
    assert.equal(count(text,/tableColumnId=/g),2);
  }
  const workbook=strFromU8(parts['xl/workbook.xml']);
  assert.match(workbook,/name="QueryInput1"/);
  assert.equal(count(workbook,/name="ExternalData_/g),2);
  assert.equal(await run(()=>serializeBook()),original);
  await openFile('Native.xlsx',file);await p.waitForFunction(()=>book.name==='Native');
  assert.deepEqual(await run(()=>book.transforms.map(c=>c.name)),['March prices','Premium','Diario']);
  assert.equal(await run(()=>queryTableLinks().length),2);
  const refresh=await run(async()=>{
    const read=()=>transformRows(transformFromRange({kind:'range',ref:'Premium[#All]'}));
    const initial=read();
    change(()=>put(book.sheets[1],0,1,'3'));
    await refreshQueries(book.sheets);
    return [initial,read(),book.sheets[3].tables[0].queryName];
  });
  assert.deepEqual(refresh,[[['sCorn','n5'],['sOats','n6']],[['sCorn','n5'],['sOats','n6'],['sRye','n3']],'Diario']);
  await enter();
  const twice=unzipSync(await download());
  const saved=strFromU8(twice['xl/workbook.xml']);
  assert.equal(count(saved,/name="ExternalData_/g),2);
  assert.equal(count(saved,/name="QueryInput/g),1);
  assert.match(saved,/\$A\$1:\$B\$4/);
  await p.setViewportSize({width:390,height:760});await enter();await shot('phone');
  assert(await dialog.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  await button('Cancel').click();
  assert.deepEqual(requests,[]);
});
