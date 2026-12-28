'use strict';
const fs=require('node:fs');
require('./harness.cjs')('Query parameters, inner joins, nested totals and a refreshed Excel table',async({p,run,menu,assert,openFile,exportFile})=>{
  const requests=[];
  p.on('request',req=>{if(/^https?:/i.test(req.url()))requests.push(req.url())});
  await run(()=>{
    loadBook({name:'Ledger',index:0,sheets:[
      sheet('Markets',[['Area','Budget'],['West','8'],['East','4'],['South','6'],['West','3']]),
      sheet('Sales',[['Area','Amount'],['West','3'],['West','5'],['East','2']]),
      sheet('Setup',[['Minimum'],['4'],['6']])
    ]});
    createTable([0,0,1,4],'Markets');
    switchTo(1);createTable([0,0,1,3],'Sales');
    switchTo(2);createTable([0,0,0,2],'Setup');switchTo(0);select(0,1);
  });
  const editor=p.locator('.transform-editor[open]'),settings=p.locator('.query-settings[open]'),src=p.locator('.query-input[open]');
  const label=(root,name)=>root.getByLabel(name,{exact:true});
  const button=(root,name)=>root.getByRole('button',{name,exact:true}).click();
  const data=()=>editor.locator('tbody tr').evaluateAll(rows=>rows.map(row=>[...row.cells].slice(1).map(c=>c.textContent)));
  const ready=async (step=0)=>{
    await p.waitForFunction(n=>{
      const dialog=document.querySelector('.transform-editor[open]');
      return dialog?.querySelector('.query-result[aria-busy=false]')&&dialog.querySelector('.query-stage.current-step button')?.ariaLabel.startsWith('Preview '+n+' ');
    },step);
    assert.equal(await editor.locator('.problem').innerText(),'');
  };
  const add=async(menu,op,other)=>{
    await label(editor,menu).selectOption(op);
    await label(src,'Source type').selectOption('table');
    await label(src,'Input data').selectOption(other+'[#All]');
    await button(src,'Use source');
    await settings.waitFor();
  };
  const apply=async step=>{await button(settings,'Add step');await ready(step)};
  const shot=async id=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-query-'+id+'.png'})};
  await menu('Data','Get & Transform…');await ready();
  await button(editor,'Select Area');await add('Combine','joinFlat','Sales');
  assert.equal(await label(settings,'Join kind').inputValue(),'inner');
  await apply(1);
  assert.deepEqual(await data(),[['West','8','3'],['West','8','5'],['East','4','2'],['West','3','3'],['West','3','5']]);
  await button(editor,'Cancel');
  await menu('Data','Get & Transform…');await ready();
  await add('Rows','parameter','Setup');
  await label(settings,'Column').selectOption('Budget');await label(settings,'Condition').selectOption('ge');
  await label(settings,'Parameter row').fill('2');await shot('parameter');await apply(1);
  assert.deepEqual(await data(),[['West','8'],['South','6']]);
  await button(editor,'Select Area');await add('Combine','joinSummary','Sales');
  await label(settings,'Measure name').fill('Tickets');await button(settings,'Add measure');
  await label(settings,'Aggregate').last().selectOption('sum');
  await label(settings,'Measure column').last().selectOption('Amount');
  await label(settings,'Measure name').last().fill('Receipts');
  await shot('summary');await apply(2);
  assert.deepEqual(await data(),[['West','8','2','8'],['South','6','0','null']]);
  await button(editor,'Advanced M');
  const advanced=p.locator('.query-advanced[open]'),code=label(advanced,'Power Query M expression');
  const text=await code.inputValue();
  assert.match(text,/Table\.AggregateTableColumn/);assert.match(text,/Table\.SelectRows.+\{1\}/);
  const validate=await run(async text=>{
    const step=compileQueryText(text),run=()=>transformationSession();
    const first=await run().run(step),direct=await run().run(compileQueryText(text.replace(/\{1\}\[#"Minimum"\]/,'[Minimum]{1}')));
    const source='Excel.CurrentWorkbook(){[Name="Markets"]}[Content]';
    const right='Excel.CurrentWorkbook(){[Name="Sales"]}[Content]';
    const joins=[];
    for(const kind of [undefined,0,4,5,6,7]){
      const s='Table.Join('+source+', "Area", '+right+', "Area"'+(kind==null?'':', '+kind)+')';
      const plan=compileQueryText(s),frame=await run().run(plan),back=await run().run(compileQueryText(writeQuery(plan)));
      joins.push([frame.cells.length/frame.columns.length,JSON.stringify(frame)===JSON.stringify(back)]);
    }
    const errors=[];
    for(const s of ['Table.Join('+source+',"Area",'+right+',"Area",9)',
      'Table.SelectRows('+source+', each [Budget] > Web.Contents("invalid"){0}[A])',
      'Table.SelectRows('+source+', each [Budget] > '+right+'{-1}[A])']){
      try{compileQueryText(s);errors.push('accepted')}catch{errors.push('rejected')}
    }
    return [JSON.stringify(first)===JSON.stringify(direct),joins,errors];
  },text);
  assert.deepEqual(validate,[true,[5,5,1,0,3,3].map(n=>[n,true]),Array(3).fill('rejected')]);
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/JoinSummary.pq',text);
  await button(advanced,'Apply steps');await ready(2);
  await label(editor,'Load to').selectOption('table');await label(editor,'Query name').fill('ReceiptsByMarket');
  await button(editor,'Load');await editor.waitFor({state:'detached'});
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/JoinSummary.xlsx',bytes);
  await openFile('Joins.xlsx',bytes);await p.waitForFunction(()=>book.name==='Joins');
  const updated=await run(async()=>{
    const sheet=book.sheets[3],item=sheet.tables[0];
    if(!item.queryName)throw Error('Missing query');
    change(()=>{put(book.sheets[2],0,2,'4');put(book.sheets[1],1,1,'9')});
    await refreshQueries(book.sheets);
    const frame=transformFromRange({kind:'range',ref:item.name+'[#All]'});
    return transformRows(frame);
  });
  assert.deepEqual(updated,[['sWest','n8','n2','n14'],['sEast','n4','n1','n2'],['sSouth','n6','n0','']]);
  assert.deepEqual(requests,[]);
});
