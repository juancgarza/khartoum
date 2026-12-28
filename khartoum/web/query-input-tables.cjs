'use strict';
const fs=require('node:fs'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Convert selected file snapshots into editable Excel inputs for Power Query',
async({p,run,assert,menu,press,click,openFile,exportFile})=>{
  const setup=await run(async()=>{
    loadBook({name:'Imported',index:0,date1904:true,sheets:[sheet('Notes',[['Month'],['May']])]});
    const left=transformFromFile('[{"Sku":"007","Qty":2,"Price":12.5},{"Sku":"=2*7","Qty":3,"Price":15}]','may.json','json');
    const right=transformFromFile('[{"Qty":4,"Sku":"023","Price":7}]','june.json','json');
    const plan={source:left,steps:[{op:'append',other:right},{op:'formula',args:['=[@Qty]*[@Price]'],labels:['Gross']}]};
    const data=transformResult(await transformationSession().run(plan));
    addQuerySheet(data,{source:'transform',plan},'Sales');
    const extra={columns:['When','Time','Missing','Label'],cells:['d45291.25','t0.75','e#DIV/0!','s=SUM(1,2)']};
    saveTransform('Activity',{source:{kind:'file',name:'logs.xlsx',frame:extra},steps:[]});
    saveTransform('Private',{source:transformFromFile('Extra\nunpublished-column\n','unused-source.csv',','),steps:[]});
    return [fileQueryInputs().length,powerQueryCandidates().filter(c=>c.ready).length];
  });
  assert.deepEqual(setup,[4,0]);
  const prepare=p.locator('.query-input-tables[open]'),exporter=p.locator('.power-export[open]');
  const button=(host,name)=>host.getByRole('button',{name,exact:true});
  const boxes=prepare.getByRole('checkbox');
  const field=i=>prepare.getByLabel('Table name '+(i+1),{exact:true});
  const apply=()=>button(prepare,'Create tables').click();
  const edit=async host=>{await button(host,'Make inputs editable…').click();await prepare.waitFor()};
  const choose=async(i,name)=>{await boxes.nth(i).check();await field(i).fill(name)};
  const shot=async n=>{
    if(process.env.AUDIT_OUT&&process.env.SHOTS)await p.screenshot({path:process.env.AUDIT_OUT+'/editable-'+n+'.png'});
  };
  await menu('Data','Queries & Connections…');await edit(p.locator('.query-manager[open]'));
  assert(await button(prepare,'Create tables').isDisabled());
  await choose(0,'May');await choose(1,'MAY');
  await apply();await prepare.getByText(/unique name/).waitFor();
  assert.equal(await run(()=>book.sheets.length),2);
  await field(1).fill('June');await choose(2,'Events');
  await prepare.locator('details summary').first().click();
  await shot('review');await apply();await prepare.waitFor({state:'detached'});
  const inspect=()=>run(()=>[fileQueryInputs().length,book.sheets.length,current().query.plan.source.ref,
    current().query.plan.steps[0].other.ref,powerQueryCandidates().filter(c=>c.ready).map(c=>c.name)]);
  const expected=[1,5,'May[#All]','June[#All]',['Activity','Sales']];
  assert.deepEqual(await inspect(),expected);
  assert.deepEqual(await run(()=>transformFromRange({kind:'range',ref:'Events[#All]'}).cells),['d45291.25','t0.75','e#DIV/0!','s=SUM(1,2)']);
  await press('Control+z');assert.deepEqual(await inspect(),[4,2,undefined,undefined,[]]);
  await press('Control+y');assert.deepEqual(await inspect(),expected);
  await press('Control+z');
  await p.click('#export');await click('Excel with Power Query…');await exporter.waitFor();
  await edit(exporter);await choose(0,'May');await choose(1,'June');
  await apply();await prepare.waitFor({state:'detached'});
  await exporter.getByText(/1 of 3 queries/).waitFor();
  await exporter.locator('summary').click();
  const m=await exporter.locator('textarea').inputValue();await shot('export');
  assert.match(m,/Excel\.CurrentWorkbook/);assert.match(m,/Table\.Combine/);assert.match(m,/Table\.AddColumn/);
  assert.doesNotMatch(m,/\.json|\.csv|File\.|\.xlsx|Web\.|Private|Activity/);
  const pending=p.waitForEvent('download');await button(exporter,'Download XLSX').click();
  const file=fs.readFileSync(await (await pending).path());
  if(process.env.AUDIT_OUT){
    fs.writeFileSync(process.env.AUDIT_OUT+'/Editable.xlsx',file);
    fs.writeFileSync(process.env.AUDIT_OUT+'/Editable.pq',m);
  }
  const parts=unzipSync(file);
  const xml=Object.keys(parts).filter(k=>k.endsWith('.xml')).map(k=>strFromU8(parts[k])).join('');
  assert.doesNotMatch(xml,/unpublished-column|unused-source.csv|may\.json|june\.json|logs\.xlsx|<f>2\*7<\/f>/);
  await openFile('Editable.xlsx',file);await p.waitForFunction(()=>book.name==='Editable');
  const test=await run(async()=>{
    const sales=()=>[2,3,4].map(row=>model.getCell(1,row,4)?.text);
    const old=sales();
    change(()=>put(book.sheets[2],1,1,'6'));
    await refreshQueries(book.sheets);
    return [old,sales(),book.transforms?.length,queryTableLinks().length,
      model.getCell(2,3,1)?.text,model.getCell(2,3,1)?.type];
  });
  assert.deepEqual(test,[['25','45','28'],['75','45','28'],1,1,'=2*7',2]);
  const rollback=await run(()=>{
    function reject(frame,protect){
      const source={kind:'file',name:'x.csv',frame};
      saveTransform('Input',{source,steps:[]});
      if(protect)book.structure={lockStructure:true};
      const before=serializeBook();
      let message;
      try{createQueryInputTables([{...fileQueryInputs().at(-1),name:'Extract'}])}catch(e){message=e.message}
      const same=before===serializeBook();
      delete book.structure;book.transforms.pop();
      return [message,same];
    }
    return [reject({columns:['Error'],cells:['e#NOT_A_CELL_ERROR!']},false),reject({columns:['Qty'],cells:['n2']},true)];
  });
  assert.match(rollback[0][0],/change a value or data type/);assert.match(rollback[1][0],/Unprotect/);
  assert(rollback.every(r=>r[1]));
});
