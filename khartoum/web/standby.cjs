'use strict';
const fs=require('node:fs'),{join,resolve}=require('node:path');
require('./harness.cjs')('Standby · filter paid guests, move a spill without clearing the old list and check the Excel files',
async({p,run,assert,press,menu,go,exportFile,openFile})=>{
  const network=[];p.on('request',r=>{if(/^https?:/i.test(r.url()))network.push(r.url())});
  const snap=async tag=>{if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:join(process.env.AUDIT_OUT,'standby-'+tag+'.png')})};
  const current=()=>run(()=>serializeBook());
  const session=(tool,args)=>run(([tool,args])=>agentSession({formulas:true}).call(tool,args),[tool,args]);
  const errors=()=>session('trace_issues',{includeInputs:true});
  const inspect={tool:'inspect_spill',args:{address:'Standby!A7',suggestSpace:true}};
  const trace={tool:'trace_issues',args:{address:'Orders!H7'}};
  const lookup={format:'khartoum.recipe/v1',steps:[trace,inspect]};
  const expected=[['Standby!A7',null],['Standby!B9','Already printed'],['Standby!D10',''],['Standby!B3',6],
    ['Standby!D3',18],['Standby!G3',432],['Standby!I3',432],['Standby!F13','READY TO PRINT'],['Orders!H7',6],['Orders!H9',18]];
  const listed=[['A02','Pérez',1,24],['A08','Vega',3,72],['C06','Reyes',5,120],['D10','Santos',2,48],['E12','García',4,96],['G02','León',3,72]];
  for(const [j,row] of listed.entries())for(const [i,value] of row.entries())expected.push(['Standby!'+'FGHI'[i]+(j+7),value]);
  const groups=[expected.slice(0,10),expected.slice(10)].map(rows=>({tool:'check_cells',args:{checks:rows.map(([address,expected])=>({address,expected}))}}));
  const checks={format:lookup.format,steps:[...groups,{tool:'trace_issues',args:{requireClean:true}}]};
  const confirmed=async()=>{
    for(const check of groups){
      const r=await session(check.tool,check.args);
      assert(r.ok,JSON.stringify(r.items.filter(q=>!q.passed)));
    }
    assert.equal((await errors()).issues,0);
    const spill=await session('inspect_spill',{address:'Standby!I12'});
    assert.equal(spill.state,'spilling');assert.equal(spill.range,'Standby!F7:I12');
    assert.deepEqual(await run(()=>[current().rows[9][3],current().merges.some(m=>selectionAddress(m)==='C11:D11')]),['=""',true]);
  };
  await p.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
  await run(()=>loadBook(standbyWorkbook()));await go('Standby!A7');
  const starting=await current(),info=await errors();
  assert.equal(info.issues,4,JSON.stringify(info));
  const diagnosis=await session(inspect.tool,inspect.args);
  assert.deepEqual(diagnosis.items.map(r=>r.kind),['value','formula','merge']);
  assert.equal(diagnosis.space,'Standby!F7:I12');
  const path=await session(trace.tool,trace.args);
  assert.equal(path.items[0].address,'Standby!A7',JSON.stringify(path));
  const book=await exportFile('Excel workbook (.xlsx)');
  const win=p.locator('.spill-window'),button=name=>win.getByRole('button',{name,exact:true});
  await menu('Audit','Inspect spill…');await snap('list');
  await button('Move formula…').click();assert.equal(await win.getByLabel('Target cell').inputValue(),'F7');
  await win.getByText('Check a result before moving').click();
  await win.getByLabel('Check cell').fill('I3');await win.getByLabel('Expected number').fill('432');
  await button('Preview move').click();
  await p.waitForFunction(()=>!document.querySelector('.spill-window button[aria-label="Preview move"]').disabled);
  assert.match(await win.getByRole('status').innerText(),/432 verified/);
  await snap('proposal');
  assert.equal(await current(),starting);await button('Move formula').click();
  await win.waitFor({state:'hidden'});await confirmed();await snap('cleared');
  const moved=await exportFile('Excel workbook (.xlsx)');
  await press('Control+z');assert.equal(await current(),starting);
  for(const [name,bytes] of [['Standby',book],['Standby-Reviewed',moved]]){
    await openFile(name+'.xlsx',bytes);await p.waitForFunction(name=>book.name===name,name);
    await go('Standby!A7');
    const compare=await session('trace_issues',{basis:'saved',requireClean:true});
    assert(compare.ok,JSON.stringify(compare));
    // Four formulas have a rich #SPILL! in the original and a different
    // type after the move. Both files must supply all 18 saved answers.
    assert.equal(compare.checked,18);
    if(name==='Standby'){
      assert.deepEqual(await session(inspect.tool,inspect.args),diagnosis);
      // The imported workbook is also a valid starting point for the move.
      await menu('Audit','Inspect spill…');
      await button('Move formula…').click();await button('Preview move').click();
      await p.waitForFunction(()=>!document.querySelector('.spill-window button[aria-label="Preview move"]').disabled);
      assert(await button('Move formula').isEnabled(),await win.innerText());
      await button('Move formula').click();await win.waitFor({state:'hidden'});
    }
    await confirmed();
  }
  await go('Orders!H7');await snap('orders');
  assert.deepEqual(network,[]);
  const json=data=>JSON.stringify(data,null,2)+'\n';
  for(const [file,bytes] of [['Standby.xlsx',book],['Standby-Reviewed.xlsx',moved],['Standby.khartoum',starting+'\n'],
    ['Standby.khrecipe.json',json(lookup)],['Standby-Checks.khrecipe.json',json(checks)]]){
    if(process.env.AUDIT_OUT)fs.writeFileSync(join(process.env.AUDIT_OUT,file),bytes);
    if(process.argv.includes('--write'))fs.writeFileSync(resolve(__dirname,'../examples',file),bytes);
  }
},{offline:true});
