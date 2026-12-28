'use strict';
const fs=require('node:fs'),{join}=require('node:path');
require('./harness.cjs')('Quoted city lists, type conversions, cross joins and a refreshable blank checklist',
async({p,run,menu,assert,openFile,press})=>{
  const network=[];p.on('request',req=>{if(/^https?:/i.test(req.url()))network.push(req.url())});
  await run(()=>{
    loadBook({name:'Checklist',index:0,sheets:[
      sheet('Crew',[['Department','Guests'],['Stage','Carla,"Soto, J."'],['Booth','Léo,東京']]),
      sheet('Agenda',[['Task'],['Briefing'],['Tools'],['Handover']])
    ]});
    createTable([0,0,1,2],'Roster');switchTo(1);createTable([0,0,0,3],'AgendaItems');switchTo(0);select(1,1);
  });
  const dialog=s=>p.locator('.'+s+'[open]'),editor=dialog('transform-editor'),settings=dialog('query-settings'),src=dialog('query-input');
  const label=(el,name)=>el.getByLabel(name,{exact:true});
  const pick=(el,name,v)=>label(el,name).selectOption(v),button=(el,name)=>el.getByRole('button',{name,exact:true}).click();
  const data=()=>editor.locator('tbody tr').evaluateAll(rows=>rows.map(row=>[...row.cells].slice(1).map(c=>c.textContent)));
  const ready=async (index=0)=>{
    await p.waitForFunction(n=>{
      const dialog=document.querySelector('.transform-editor[open]');
      return dialog?.querySelector('.problem')?.textContent||
        dialog?.querySelector('.query-result[aria-busy=false]')&&dialog.querySelector('.query-stage.current-step button')?.ariaLabel.startsWith('Preview '+n+' ');
    },index);
    assert.equal(await editor.locator('.problem').innerText(),'');
  };
  const apply=async index=>{await button(settings,'Add step');await ready(index)};
  const shot=async name=>{if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:join(process.env.AUDIT_OUT,'cleanup-'+name+'.png')})};
  await menu('Data','Get & Transform…');await ready();
  await pick(editor,'Columns','split');await pick(settings,'Column','Guests');
  await pick(settings,'Split at','rows');await label(settings,'Respect CSV quotes').check();
  assert(await label(settings,'Output names').isHidden());await shot('rows');await apply(1);
  const guests=[['Stage','Carla'],['Stage','Soto, J.'],['Booth','Léo'],['Booth','東京']];
  assert.deepEqual(await data(),guests);
  await pick(editor,'Combine','cross');await pick(src,'Source type','table');await pick(src,'Input data','AgendaItems[#All]');
  await button(src,'Use source');await settings.waitFor();
  assert.match(await settings.innerText(),/12 rows/);await label(settings,'Prefix').fill('');
  await shot('cross');await apply(2);assert.equal((await data()).length,12);
  await pick(editor,'Add column','constant');await label(settings,'New column').fill('Attendance');
  assert.equal(await label(settings,'Value type').inputValue(),'');await apply(3);
  await pick(editor,'Reshape','pivot');await pick(settings,'Pivot column','Task');await pick(settings,'Values column','Attendance');
  await apply(4);await shot('matrix');
  assert.deepEqual(await data(),guests.map(g=>[...g,'null','null','null']));
  await button(editor,'Advanced M');
  const advanced=dialog('query-advanced'),code=await label(advanced,'Power Query M expression').inputValue();
  for(const word of ['Table.ExpandListColumn','QuoteStyle.Csv','Table.ExpandTableColumn','each null','Table.Pivot'])assert(code.includes(word));
  await button(advanced,'Apply steps');await ready(4);
  await pick(editor,'Load to','table');await label(editor,'Query name').fill('CrewChecklist');
  await button(editor,'Load');await editor.waitFor({state:'detached'});
  const output=await run(()=>{
    const candidates=powerQueryCandidates(),plan=powerQueryExport(candidates,new Set(candidates.filter(q=>q.ready)));
    return {count:plan.records.length,bytes:toBase64(excelBytes(false,new Set(),false,plan))};
  });
  assert.equal(output.count,1);
  const excel=Buffer.from(output.bytes,'base64');
  if(process.env.AUDIT_OUT){
    fs.writeFileSync(join(process.env.AUDIT_OUT,'Checklist.xlsx'),excel);
    fs.writeFileSync(join(process.env.AUDIT_OUT,'Checklist.pq'),code);
  }
  await openFile('Checklist.xlsx',excel);await p.waitForFunction(()=>book.importKind==='xlsx');
  const again=await run(async()=>{
    change(()=>{put(book.sheets[0],1,2,'Léo,東京,"Lee, Em"');put(book.sheets[1],0,2,'Safety')});
    const prior=serializeBook();
    let reason='';
    try{await refreshQueries(book.sheets)}catch(e){reason=e.message}
    if(!reason.includes('Column names or order changed')||prior!==serializeBook())throw Error('Expected an atomic refusal on changed headers.');
    change(()=>put(book.sheets[1],0,2,'Tools'));
    await refreshQueries(book.sheets);
    const table=book.sheets[2].tables[0];
    const frame=transformFromRange({kind:'range',ref:table.name+'[#All]'});
    return {connection:table.queryName,columns:frame.columns,rows:transformRows(frame)};
  });
  assert.equal(again.connection,'CrewChecklist');
  assert.deepEqual(again.columns,['Department','Guests','Briefing','Tools','Handover']);
  assert.deepEqual(again.rows.at(-1),['sBooth','sLee, Em','','','']);
  assert.equal(again.rows.length,5);
  await press('Control+z');assert.equal(await run(()=>book.sheets[2].tables[0].range[3]),4);
  const check=await run(async()=>{
    const source='Excel.CurrentWorkbook(){[Name="Roster"]}[Content]';
    const split='Splitter.SplitTextByDelimiter(",", QuoteStyle.Csv)';
    const list='let itemType = (type nullable text) meta [Serialized.Text = true] in type {itemType}';
    const rows='Table.ExpandListColumn(Table.TransformColumns('+source+', {{"Guests", '+split+', '+list+'}}), "Guests")';
    const single='Table.SplitColumn('+source+', "Guests", '+split+', {"First","Second"})';
    const pairs=[];
    for(const text of [rows,single,
      'Table.SplitColumn('+source+', "Guests", '+split+', 2)',
      'Table.ExpandListColumn(Table.TransformColumns('+source+', {{"Guests", each Text.Split(_,",")}}),"Guests")']){
      const plan=compileQueryText(text),a=await transformationSession().run(plan);
      const b=await transformationSession().run(compileQueryText(writeQuery(plan)));
      pairs.push([a.cells.length/a.columns.length,JSON.stringify(a)===JSON.stringify(b),a.cells[2]]);
    }
    const invalid=[rows.replace('Serialized.Text','UserCode'),rows.replace(list,'type {number}'),
      rows.replace('QuoteStyle.Csv','QuoteStyle.Csv, CsvStyle.QuoteAlways'),rows.replace('{itemType}','{opaque}'),
      rows.replace('true','Web.Contents("private")'),rows.replace('), "Guests")','), "Department")'),
      single.replace('{"First","Second"}','99999999'),single.replace('{"First","Second"}','2, null, ExtraValues.List')];
    const rejected=invalid.map(text=>{try{compileQueryText(text);return false}catch{return true}});
    return {pairs,rejected};
  });
  assert.deepEqual(check.pairs.map(([n,equal])=>[n,equal]),[[5,true],[2,true],[2,true],[7,true]]);
  assert.equal(check.pairs[1][2],'sSoto, J.');assert(check.rejected.every(Boolean),JSON.stringify(check.rejected));
  assert.deepEqual(network,[]);
},{offline:true});
