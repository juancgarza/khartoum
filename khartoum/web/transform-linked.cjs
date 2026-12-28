'use strict';
require('./harness.cjs')('Linked sources, refresh order, table growth, protection and saved query dependencies',async({p,run,assert})=>{
  await run(async()=>{
    loadBook({name:'Transfers',index:0,sheets:[sheet('Input',[['Code','Qty'],['K','2'],['L','3']])]});
    const query={source:'local',sql:"SELECT 'A' AS Code, 3 AS Qty UNION ALL SELECT 'B', 4"};
    const data=await databaseCall('local','query',sqlRequest(query.sql));
    addQuerySheet(data,query,'Data feed');
    const plan={source:{kind:'sheet',ref:"'Data feed'!$A$1"},steps:[{op:'formula',args:['=[@Qty]*2'],labels:['Double']}]};
    saveTransform('First',plan);
    const calc={source:{kind:'connection',name:'First'},steps:[{op:'filter',fields:['Qty'],mode:'gt',args:['n3']}]};
    const rows=await transformationSession().run(calc);
    addQuerySheet(transformResult(rows),{source:'transform',plan:calc},'Filtered');
    moveSheet(2,0);
  });
  const read=()=>run(()=>[current().name,current().query.height,valueAt(1,1),valueAt(2,1),valueAt(2,2)]);
  assert.deepEqual(await read(),['Filtered',2,'4','8','']);
  const mutate=()=>run(()=>change(()=>{
    book.sheets[2].query.sql="SELECT 'A' AS Code, 6 AS Qty UNION ALL SELECT 'B', 7 UNION ALL SELECT 'C', 1";
    put(current(),0,2,'Reserved');
  }));
  await mutate();
  const refresh=()=>run(()=>refreshQueries(book.sheets));
  await assert.rejects(refresh(),/needs space at A3/);
  assert.equal(await run(()=>valueAt(0,2)),'Reserved');
  assert.equal(await run(()=>book.sheets[2].query.height),3);
  assert.deepEqual(await read(),['Filtered',2,'4','8','']);
  await run(()=>change(()=>put(current(),0,2,'')));await refresh();
  assert.deepEqual(await read(),['Filtered',3,'6','12','14']);
  assert.equal(await run(()=>book.sheets[2].query.height),4);
  await p.click('#undo');
  assert.deepEqual(await read(),['Filtered',2,'4','8','']);
  assert.equal(await run(()=>book.sheets[2].query.height),3);
  await p.click('#redo');
  await run(()=>{
    saveTransform('Source with spaces',book.transforms[0].plan,book.transforms[0]);
    const tab=book.sheets[2];change(()=>{model.renameSheet(2,"O'Brien");tab.name="O'Brien";refreshFormulas()});
  });
  assert.equal(await run(()=>current().query.plan.source.name),'Source with spaces');
  assert.equal(await run(()=>book.transforms[0].plan.source.ref),"'O''Brien'!$A$1");
  await refresh();
  await assert.rejects(run(()=>saveTransform('Next',{source:{kind:'connection',name:'Source with spaces'},steps:[]},book.transforms[0])),/Circular/i);
  await assert.rejects(run(()=>saveTransform('Next',{source:{kind:'sheet',ref:'Filtered!A1'},steps:[]},book.transforms[0])),/Circular/i);
  await assert.rejects(run(()=>transformationSession().run({source:{kind:'local',sql:'DELETE FROM table1'},steps:[]})),/Invalid query source/);
  await assert.rejects(run(()=>transformationSession().run({source:{kind:'range',ref:'A1:B3'},steps:[]})),/source worksheet/);
  await assert.rejects(run(async()=>{
    const run=transformationSession();const work=run.run({source:{kind:'sheet',ref:'Input!A1'},steps:[]});
    change(()=>put(current(),4,3,'Edited'));await work;
  }),/workbook changed/);
  await assert.rejects(run(async()=>{
    const controller=new AbortController(),work=transformationSession({signal:controller.signal}).run(book.transforms[0].plan);
    controller.abort();await work;
  }),/canceled/);
  await run(async()=>{
    switchTo(1);
    createTable([0,0,1,2],'Ledger');
    const plan={source:{kind:'range',ref:'Ledger[#All]'},steps:[{op:'group',fields:[],args:['sum','Qty'],labels:['Total']}]};
    const frame=await transformationSession().run(plan);
    addQuerySheet(transformResult(frame),{source:'transform',plan},'Summary');
  });
  assert.equal(await run(()=>valueAt(0,1)),'5');
  await run(async()=>{
    switchTo(1);const table=current().tables[0];
    change(()=>{rewriteTable(table,'rename','Readings');table.name='Readings'});
    change(()=>{put(current(),0,3,'M');put(current(),1,3,'15')});
    if(table.range[3]!==3)resizeTable(table,[0,0,1,3]);
    switchTo(3);await refreshQueries();
  });
  assert.equal(await run(()=>current().query.plan.source.ref),'Readings[#All]');
  assert.equal(await run(()=>valueAt(0,1)),'20');
  await run(()=>change(()=>{current().query.plan.source={kind:'sheet',ref:'Filtered!A1'};
    book.sheets[0].query.plan.source={kind:'sheet',ref:'Summary!A1'}}));
  await assert.rejects(refresh(),/circular query dependency/i);
  await p.click('#undo');
  const stripped=await run(async()=>{
    const file=portableFile({queries:false}),html=await file.text();
    const wb=openPortableFile(html);
    return [wb.transforms==null,wb.sheets.some(s=>s.query),wb.sheets[3].rows[1][0]];
  });
  assert.deepEqual(stripped,[true,false,'20']);
  const typed=await run(async()=>{
    const input=transformFromFile('[{"Code":"001","Qty":4,"Live":true},{"Live":false,"Note":"=1+1"}]','log.json');
    const result=await transformationSession().run({source:input,steps:[{op:'index',labels:['Line'],count:10,delta:-1}]});
    return [result.columns,...transformRows(result)];
  });
  assert.deepEqual(typed,[['Code','Qty','Live','Note','Line'],['s001','n4','b1','','n10'],['','','b0','s=1+1','n9']]);
});
