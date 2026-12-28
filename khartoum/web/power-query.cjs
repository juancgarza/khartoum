'use strict';
const {unzipSync,strFromU8,zipSync,strToU8}=require('fflate'),fs=require('node:fs');
require('./harness.cjs')('Power Query M, linked result tables, saved outputs and safe import',async({p,run,assert,menu,exportFile,openFile})=>{
  const requests=[];
  p.on('request',req=>{if(/^https?:/i.test(req.url()))requests.push(req.url())});
  await run(()=>{
    loadBook({name:'Test',index:0,sheets:[sheet('Sales data',[
      ['Region','Units','Price'],['West','5','2'],['West','3','3'],['East','6','4'],['West','1','5']
    ])]});createTable([0,0,2,4],'Sales');
  });
  const source=[
    'let',
    '    Source = Excel.CurrentWorkbook(){[Name="Sales"]}[Content],',
    '    #"Filter rows" = Table.SelectRows(Source, each [Units] >= 3),',
    '    Amount = Table.AddColumn(#"Filter rows", "Amount", each [Units] * [Price]),',
    '    Grouped = Table.Group(Amount, {"Region"}, {{"Total", each List.Sum([Amount]), type number}, {"Count", each Table.RowCount(_), Int64.Type}}),',
    '    Ordered = Table.Sort(Grouped, {{"Total", Order.Descending}})',
    'in Ordered'
  ].join('\n');
  const editor=p.locator('.transform-editor[open]'),advanced=p.locator('.query-advanced[open]');
  const button=(root,name)=>root.getByRole('button',{name,exact:true}).click();
  const label=(root,name)=>root.getByLabel(name,{exact:true});
  await menu('Data','Get & Transform…');
  await button(editor,'Advanced M');
  const code=label(advanced,'Power Query M expression');
  assert.match(await code.inputValue(),/Name="Sales"/);
  for(const bad of [
    'let Source=Web.Contents("https://example.invalid") in Source',
    'let Source=File.Contents("input") in Source',
    'let Source=Expression.Evaluate("1") in Source',
    'let X=Y,Y=X in X','let Source=Sql.Database("host","db") in Source'
  ]){
    await code.fill(bad);await button(advanced,'Apply steps');
    assert.ok(await advanced.locator('.problem').innerText());
  }
  await code.fill(source);await button(advanced,'Check steps');
  assert.match(await advanced.locator('[role=status]').innerText(),/4 steps/);
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-query-m.png'});
  const transfer=p.waitForEvent('download');await button(advanced,'Download .pq');
  const downloaded=await transfer;assert.match(downloaded.suggestedFilename(),/\.pq$/);
  const saved=fs.readFileSync(await downloaded.path(),'utf8');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Grouped.pq',saved);
  const rewrites=await run(async text=>{
    const plan=compileQueryText(text),frame=await transformationSession().run(plan);
    return {names:frame.columns,rows:transformRows(frame)};
  },saved);
  assert.deepEqual(rewrites,{names:['Region','Total','Count'],rows:[['sEast','n24','n1'],['sWest','n19','n2']]});
  await button(advanced,'Apply steps');await editor.locator('.query-stage.current-step').getByText('4 · Sort rows',{exact:true}).waitFor();
  await label(editor,'Load to').selectOption('table');await label(editor,'Query name').fill('Results');
  await button(editor,'Load');await editor.waitFor({state:'detached'});
  await run(()=>change(()=>put(current(),4,0,'=SUM(Results[Total])')));
  assert.deepEqual(await run(()=>[current().name,valueAt(4,0),tableAt().queryName]),['Results','43','Results']);
  const output=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/PowerQuery.xlsx',output);
  const parts=unzipSync(output);
  assert.match(strFromU8(parts['customXml/item1.xml']),/urn:khartoum:worksheet-queries/);
  assert(!parts['xl/connections.xml']);
  const flat=unzipSync(await exportFile('Excel values only (.xlsx)'));
  assert(!Object.keys(flat).some(path=>path.startsWith('customXml/')));
  await openFile('Refresh.xlsx',output);await p.waitForFunction(()=>book.name==='Refresh');
  assert.deepEqual(await run(()=>[book.transforms?.[0]?.name,tableAt().queryName]),['Results','Results']);
  await run(()=>{
    switchTo(0);
    const t=current().tables[0];
    change(()=>{put(current(),0,5,'South');put(current(),1,5,'5');put(current(),2,5,'6')});
    if(t.range[3]<5)resizeTable(t,[0,0,2,5]);
    switchTo(1);change(()=>put(current(),0,3,'Occupied'));
  });
  await assert.rejects(run(()=>refreshQueries(book.sheets)),/needs space/);
  assert.equal(await run(()=>valueAt(4,0)),'43');
  await run(()=>change(()=>put(current(),0,3,'')));
  await menu('Data','Refresh table query');
  await p.waitForFunction(()=>valueAt(4,0)==='73');
  assert.deepEqual(await run(()=>[tableAt().range,valueAt(0,1),valueAt(1,1)]),[[0,0,2,3],'South','30']);
  await p.click('#undo');assert.equal(await run(()=>valueAt(4,0)),'43');
  await p.click('#redo');
  await run(async()=>{
    const plan={source:{kind:'range',ref:'Results[#All]'},steps:[{op:'group',labels:['Gross'],args:['sum','Total']}]};
    addQuerySheet(transformResult(await transformationSession().run(plan)),{source:'transform',plan},'Gross');
    moveSheet(2,0);change(()=>put(book.sheets[1],1,1,'10'));
    await refreshQueries(book.sheets);
  });
  assert.equal(await run(()=>valueAt(0,1)),'83');
  assert.deepEqual(await run(async()=>{
    const stripped=openPortableFile(await portableFile({queries:false}).text());
    return [!!stripped.transforms,!!stripped.sheets[0].query,!!stripped.sheets[2].tables[0].queryName];
  }),[false,false,false]);
  const changed=strFromU8(parts['xl/worksheets/sheet2.xml']).replace('<v>24</v>','<v>42</v>');
  assert.match(changed,/<v>42<\/v>/);
  parts['xl/worksheets/sheet2.xml']=strToU8(changed);
  await openFile('Modified.xlsx',Buffer.from(zipSync(parts)));await p.waitForFunction(()=>book.name==='Modified');
  assert.deepEqual(await run(()=>[valueAt(1,1),!!tableAt().queryName,!!book.transforms]),['42',false,true]);
  const errors=await run(()=>{
    const errors=[];
    for(const bad of [
      'let Input = Excel.CurrentWorkbook(){[Name="Sales"]}[Content], Filter = Table.SelectRows(Input, each Web.Contents("https://invalid.test")) in Filter',
      'let A = Table.Combine({A}) in A','('.repeat(900)+'1'+')'.repeat(900),
      'let Source = Excel.CurrentWorkbook(){[Name="Sales"]}[Content], X = Table.Sort(Source, Text.From("Units")) in X'
    ]){
      try{compileQueryText(bad);errors.push(bad)}catch{}
    }
    return errors;
  });
  assert.deepEqual(errors,[]);assert.deepEqual(requests,[]);
});
