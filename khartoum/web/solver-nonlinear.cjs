'use strict';
const fs=require('node:fs'),path=require('node:path'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Nonlinear Solver proposals, constraints, macros, undo and Excel options',
async({p,run,assert,go,menu,press,exportFile,openFile})=>{
  await run(()=>{
    const s=sheet('Capacity',[
      ['Production','Bolts','Pins','Weighted output','Capacity used','Available'],
      ['Plan','0.1','0.5','=SUMPRODUCT(B2:C2,B3:C3)','=SUMSQ(B2:C2)','1'],
      ['Rate','3','4']
    ]);
    loadBook({name:'Factory',index:0,sheets:[s]});
  });
  const shot=async name=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-nonlinear-'+name+'.png'})};
  const panel=p.locator('dialog.solver-panel'),field=label=>panel.getByLabel(label,{exact:true});
  const button=name=>panel.getByRole('button',{name,exact:true}).click();
  const solve=async()=>{
    await button('Solve');
    await p.waitForFunction(()=>document.querySelector('.solver-panel .primary')?.textContent!=='Solving…');
    assert.equal(await panel.locator('.problem').textContent(),'');
  };
  const near=(a,b)=>assert.ok(Math.abs(a-b)<1e-5,a+' != '+b);
  const get=()=>run(()=>[+raw(1,1),+raw(2,1),+valueAt(3,1),current().scenarios?.length||0,book.sheets.length]);
  await go('D2');await menu('Data','Solver…');
  await field('Solving method').selectOption('1');
  await field('By changing cells').fill('B2:C2');
  await field('Constraint cells 1').fill('E2');
  await field('Limit 1').fill('F2');
  await field('Starting points').fill('3');
  await field('Iterations').fill('115');
  await field('Derivatives').selectOption('1');
  await shot('settings');
  await p.setViewportSize({width:390,height:844});
  assert.ok(await panel.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  await shot('mobile');
  await solve();
  near(await panel.locator('.solver-result strong').textContent(),5);
  assert.match(await panel.locator('.solver-preview').textContent(),/Local solution · 2 changing cells · \d+ iterations · \d+ evaluations/);
  assert.deepEqual(await get(),[0.1,0.5,2.3,0,1]);
  await field('Save values as a scenario').check();
  await field('Scenario name').fill('Full capacity');
  await field('Create answer report').check();
  await shot('proposal');
  await p.setViewportSize({width:1320,height:895});
  await button('Apply solution');
  assert.equal(await run(()=>current().name),'Solver Results');
  near(await run(()=>+valueAt(3,5)),5);
  await press('Control+z');
  assert.deepEqual(await get(),[0.1,0.5,2.3,0,1]);
  await press('Control+y');
  await run(()=>switchTo(0));
  const state=await get();
  state.forEach((v,i)=>near(v,[0.6,0.8,5,1,2][i]));
  const opts=await run(()=>savedSolver());
  assert.equal(opts.method,'1');assert.equal(opts.starts,3);assert.equal(opts.iterations,115);
  assert.equal(opts.forward,true);
  const file=await exportFile('Excel workbook (.xlsx)');
  const xml=strFromU8(unzipSync(file)['xl/workbook.xml']);
  for(const [key,value] of Object.entries({eng:1,drv:1,msl:1,itr:115,khstarts:3}))
    assert.match(xml,new RegExp('name="solver_'+key+'"[^>]*>'+value+'<'));
  if(process.env.AUDIT_OUT)fs.writeFileSync(path.join(process.env.AUDIT_OUT,'Nonlinear.xlsx'),file);
  await openFile('Nonlinear.xlsx',file);await p.waitForFunction(()=>book.name==='Nonlinear');
  assert.deepEqual(await run(()=>savedSolver()),opts);
  const macros=await run(()=>['SOLVE SAVED','SOLVE MAX D2 B2:C2 NONLINEAR E2<=F2'].map(command=>{
    const draft=stageMacro('SET B2 0.2\nSET C2 0.3\n'+command);
    return draft.next.sheets[0].rows[1].slice(1,3).map(Number);
  }));
  for(const [x,y] of macros){near(x,0.6);near(y,0.8)}
  await menu('Data','Solver…');
  assert.equal(await field('Solving method').inputValue(),'1');
  assert.equal(await field('Starting points').inputValue(),'3');
  assert.equal(await field('Derivatives').inputValue(),'1');
  await field('Optimize').selectOption('3');await field('Target value').fill('4');
  await solve();
  near(await panel.locator('.solver-result strong').textContent(),4);
  await button('Edit model');
  await button('Add constraint');
  await field('Constraint cells 2').fill('B2:C2');
  await field('Comparison 2').selectOption('4');
  await button('Solve');
  assert.match(await panel.locator('.problem').textContent(),/integer or binary/);
  await field('Ignore integer constraints').check();
  await solve();await button('Cancel');
  assert.deepEqual(await get(),state);
  const failures=await run(async()=>{
    const errors=[],options=savedSolver();
    for(const config of [{starts:17},{iterations:0},{direction:3,goal:'6'},{method:'3'}]){
      try{await solverTrial({...options,...config},new AbortController().signal);errors.push('success')}
      catch(e){errors.push(e.message)}
    }
    return errors;
  });
  [/starting points/,/iterations/,/feasible|converge|limit|solution|stalled|satisfy/,/supported/].forEach((re,i)=>assert.match(failures[i],re));
  assert.deepEqual(await get(),state);
  const spill=await run(async()=>{
    const s=sheet('Spilled',[['2','=SEQUENCE(3,1,A1)','=(B3-8)^2']]);
    loadBook({name:'Array',index:0,sheets:[s]});
    const test=await solverTrial({objective:'C1',direction:2,method:'1',changing:'A1',nonnegative:true,constraints:[]},new AbortController().signal);
    const staged=stageMacro('SOLVE MIN C1 A1 NONLINEAR');
    return [test.answer.x[0],+staged.next.sheets[0].rows[0][0],+raw(0,0)];
  });
  near(spill[0],6);near(spill[1],6);assert.equal(spill[2],2);
});
