'use strict';
const fs=require('node:fs'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Solver proposals, reports, model references, cancellation and Excel export',
async({p,run,assert,go,menu,press,exportFile,openFile})=>{
  await run(()=>{
    const s=sheet("Factory, O'Brien",[
      ['Plan','Day','Night','Total','Limit'],
      ['Batches','1','1','=SUM(B2:C2)'],
      ['Profit','5','3','=SUMPRODUCT(B2:C2,B3:C3)'],
      ['Hours','1','1','=SUMPRODUCT($B$2:$C$2,B4:C4)','7'],
      ['Balance','1','-1','=SUMPRODUCT($B$2:$C$2,B5:C5)','2']
    ]);
    loadBook({name:'Capacity',index:0,sheets:[s]});
  });
  const shot=async name=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-solver-'+name+'.png'})};
  const panel=p.locator('dialog.solver-panel');
  const field=label=>panel.getByLabel(label,{exact:true});
  const pressButton=name=>panel.getByRole('button',{name,exact:true}).click();
  const clickSolve=async()=>{
    await pressButton('Solve');
    await p.waitForFunction(()=>document.querySelector('.solver-panel .primary')?.textContent!=='Solving…');
    assert.equal(await panel.locator('.problem').textContent(),'');
  };
  const get=()=>run(()=>[raw(1,1),raw(2,1),valueAt(3,2),current().scenarios?.length||0,(book.names||[]).length]);
  const original=['1','1','8',0,0];
  await go('D3');await menu('Data','Solver…');
  assert.equal(await field('Set objective').inputValue(),'D3');
  await field('By changing cells').fill('B2, C2');
  await field('Constraint cells 1').fill('D4:D5');
  await field('Limit 1').fill('E4:E5');
  await clickSolve();
  const value=panel.locator('.solver-result strong');
  assert.equal(await value.textContent(),'30');
  await shot('continuous');
  await pressButton('Edit model');
  await pressButton('Add constraint');
  await field('Constraint cells 2').fill('B2:C2');
  await field('Comparison 2').selectOption('4');
  await shot('parameters');
  await p.setViewportSize({width:390,height:844});
  assert.ok(await panel.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  await shot('mobile');
  await clickSolve();
  assert.equal(await value.textContent(),'29');
  assert.deepEqual(await get(),original);
  await field('Save values as a scenario').check();
  await field('Scenario name').fill('Whole batches');
  await field('Create answer report').check();
  assert.ok(await panel.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  await shot('mobile-results');
  await p.setViewportSize({width:1320,height:895});
  await shot('proposal');
  await pressButton('Apply solution');
  assert.equal(await run(()=>current().name),'Solver Results');
  assert.equal(await run(()=>valueAt(3,5)),'29');
  await shot('report');
  await press('Control+z');
  assert.deepEqual(await get(),original);
  await press('Control+y');
  await run(()=>switchTo(0));
  const after=await get();
  assert.deepEqual(after.slice(0,4),['4','3','29',1]);
  assert.ok(after[4]>10);
  const staged=await run(()=>{
    const draft=stageMacro('SET B2 0\nSET C2 0\nSET E4 8\nSOLVE SAVED\nASSERT D3 34');
    const test=stageMacro('SOLVE MAX D3 B2:C2 D4:D5<=E4:E5\nASSERT D3 30');
    return [draft.next.sheets[0].rows[1].slice(1,3),test.next.sheets[0].rows[1].slice(1,3)];
  });
  assert.deepEqual(staged,[['5','3'],['4.5','2.5']]);
  assert.deepEqual(await get(),after);
  const before=await run(()=>savedSolver());
  assert.equal(before.changing,'B2, C2');
  assert.equal(before.constraints[1].relation,4);
  await run(()=>{
    change(()=>{model.renameSheet(0,"Second, O'Brien");current().name="Second, O'Brien";refreshFormulas()});
    select(0,0);shiftGrid('row',false);
  });
  const changed=await run(()=>savedSolver());
  assert.equal(changed.objective,'D4');assert.equal(changed.changing,'B3, C3');
  assert.equal(changed.constraints[0].left,'D5:D6');
  const file=await exportFile('Excel workbook (.xlsx)');
  const xml=strFromU8(unzipSync(file)['xl/workbook.xml']);
  assert.match(xml,/<definedName [^>]*name="solver_adj"[^>]*hidden="1"/);
  assert.match(xml,/solver_rhs2[^>]*>"integer"</);
  if(process.env.SOLVER_XLSX)fs.writeFileSync(process.env.SOLVER_XLSX,file);
  await openFile('Solved.xlsx',file);await p.waitForFunction(()=>book.name==='Solved');
  assert.deepEqual(await run(()=>book.importWarnings||[]),[]);
  assert.deepEqual(await run(()=>savedSolver()),changed);
  await menu('Data','Solver…');
  assert.equal(await field('By changing cells').inputValue(),'B3, C3');
  await field('Ignore integer constraints').check();
  await clickSolve();assert.equal(await value.textContent(),'30');
  await run(()=>writeCells(()=>set(1,2,'3')));
  await pressButton('Apply solution');
  assert.match(await panel.locator('.problem').textContent(),/changed/);
  await pressButton('Cancel');
  assert.equal(await run(()=>raw(1,2)),'3');
  await press('Control+z');
  await menu('Data','Solver…');await pressButton('Remove constraint 2');
  await field('Optimize').selectOption('3');await field('Target value').fill('20');
  await clickSolve();assert.equal(await value.textContent(),'20');
  await pressButton('Cancel');
  assert.equal(await run(()=>valueAt(3,3)),'29');
  const checks=await run(async()=>{
    const errors=[];
    const opts=savedSolver();
    const attempt=async overrides=>{
      try{await solverTrial({...opts,...overrides},new AbortController().signal);errors.push('unexpected success')}
      catch(e){errors.push(e.message)}
    };
    await attempt({constraints:[]});
    await attempt({constraints:[{left:'B3',relation:1,right:'-3'}]});
    await attempt({constraints:[{left:'B3:C3',relation:1,right:'E5:E6'}]});
    await attempt({changing:'B3:C3,C3'});
    await attempt({changing:'D4'});
    await attempt({constraints:[{left:'C4',relation:5,right:''}]});
    const stop=new AbortController(),flight=solverTrial(opts,stop.signal);
    stop.abort();
    try{await flight;errors.push('unexpected success')}catch(e){errors.push(e.message)}
    return errors;
  });
  [/unbounded/,/No feasible/,/same dimensions/,/overlap/,/editable/,/changing cell/,/stopped/].forEach((re,i)=>assert.match(checks[i],re));
});
