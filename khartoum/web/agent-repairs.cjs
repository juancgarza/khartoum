'use strict';
const fs=require('node:fs');
require('./harness.cjs')('Formula scans, source-derived proposals, stale repair detection and one-step undo',
async({run,p,go,press,assert,menu,openFile,exportFile})=>{
  const desk=p.locator('.agent-workbench[open]');
  const button=name=>desk.getByRole('button',{name,exact:true});
  const field=name=>desk.getByLabel(name,{exact:true});
  const click=label=>button(label).click();
  const shot=async name=>{if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:process.env.AUDIT_OUT+'/'+name+'.png'})};
  const message=()=>desk.locator('.problem').textContent();
  const snapshots=()=>run(()=>[serializeBook(),undo.length]);
  const request=[];
  p.on('request',r=>{if(/^https?:/.test(r.url()))request.push(r.resourceType())});
  async function open(data){
    await menu('Review','Agent workbench…');await click('Review proposal');
    await field('Proposal JSON').fill(JSON.stringify(data));await click('Check proposal');
  }
  const setup=()=>run(()=>{
    const rows=[['Tickets','Price','Gross','Fee','0.08']];
    for(let k=2;k<=13;k++)rows.push([String(k),'10','=A'+k+'*B'+k,'=ROUND(C'+k+'*$E$1,2)']);
    rows[2][2]='';rows[3][2]='';rows[5][2]='60';rows[7][2]='=A8+B8';rows[10][3]='=C11*0.5';
    rows.push(['Total','','=SUM(C2:C13)','=SUM(D2:D13)']);
    loadBook({name:'Weekly',index:0,sheets:[sheet('Sales',rows)]});
    select(2,1);
  });
  await setup();
  const baseline=await snapshots();
  const read=()=>run(()=>[raw(2,2),raw(2,3),raw(2,5),raw(2,7),raw(3,10),valueAt(2,13),valueAt(3,13)]);
  const before=await read();
  await menu('Review','Check formula patterns…');
  assert.equal(await message(),'');
  assert.equal(await field('Scan range').inputValue(),'Sales!A1:E14');
  const table=desk.getByRole('table',{name:'Formula exceptions'});
  assert.equal(await table.locator('tbody tr').count(),5);
  assert.match(await table.innerText(),/From C2 and C5/);
  assert.match(await table.innerText(),/=ROUND\(C11\*\$E\$1,2\)/);
  assert(await button('Review selected').isDisabled());
  await field('Check direction').selectOption('across');
  assert.equal(await table.count(),0);
  await field('Check direction').selectOption('both');
  await field('Watch results').fill('C14, D14');
  for(const cell of ['C3','C4','C6','C8','D11'])await field('Select Sales!'+cell).check();
  await shot('repair-list');
  await click('Review selected');
  assert.equal(await message(),'');
  assert.match(await desk.getByRole('table',{name:'Formula repairs'}).innerText(),/Same result/);
  assert.match(await desk.getByRole('table',{name:'Watched results'}).innerText(),/900/);
  await shot('repair-trial');
  assert.deepEqual(await snapshots(),baseline);
  await click('Back');
  assert(await field('Select Sales!C3').isChecked());
  await click('Review selected');
  const pending=p.waitForEvent('download');await click('Save proposal');
  const file=await pending,plan=JSON.parse(fs.readFileSync(await file.path()));
  assert.equal(plan.format,'khartoum.formula-repairs/v1');assert.equal(plan.edits[2].from,'60');
  assert.equal(plan.edits[2].after.value,60);assert.equal(plan.watch[0].to.value,900);
  await click('Apply 5 formulas');
  const after=['=A3*B3','=A4*B4','=A6*B6','=A8*B8','=ROUND(C11*$E$1,2)','900','72'];
  assert.deepEqual(await read(),after);
  await press('Control+z');assert.deepEqual(await read(),before);
  await press('Control+y');assert.deepEqual(await read(),after);
  await press('Control+z');assert.deepEqual(await read(),before);
  // A proposal may mention the replacement for display. It is never the
  // source of the expression sent for calculation.
  for(const change of [
    plan=>plan.edits[0].to='=HYPERLINK("https://invalid.example/","Click")',
    plan=>plan.edits[0].to='=A3*B3+0',plan=>plan.edits[0].neighbors[0][0]='Sales!A2',
    plan=>plan.edits[1].before.value='hidden',plan=>plan.watch[0].to.value=901,
    plan=>plan.edits[0].address='Sales!C2',plan=>plan.workbook='Other'
  ]){
    const altered=structuredClone(plan);change(altered);
    const refused=await run(data=>{try{reviewAgentPlan(data);return false}catch{return true}},altered);
    assert(refused);
  }
  await open(plan);assert.equal(await message(),'');
  await run(()=>writeCells(()=>set(0,3,'99')));
  await click('Apply 5 formulas');
  assert.match(await message(),/changed|no longer/);
  await press('Escape');await press('Control+z');assert.deepEqual(await read(),before);
  await open(plan);await click('Apply 5 formulas');
  assert.deepEqual(await read(),after);
  const book=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Repaired.xlsx',book);
  await openFile('Repaired.xlsx',book);await p.waitForFunction(()=>book.name==='Repaired');
  assert.deepEqual(await read(),after);
  await go('A3');await run(()=>writeCells(()=>set(0,2,'8')));
  assert.deepEqual((await read()).slice(-2),['950','76']);
  await setup();await go('C3');
  await p.setViewportSize({width:390,height:844});
  await run(()=>agentWorkbench('patterns'));
  await field('Select Sales!C6').check();await shot('repair-mobile');
  assert(await desk.evaluate(d=>d.scrollWidth<=d.clientWidth+1));
  await click('Review selected');await shot('repair-mobile-trial');
  assert(await desk.evaluate(d=>d.scrollWidth<=d.clientWidth+1));
  await click('Apply 1 formula');
  assert.equal((await read())[2],'=A6*B6');
  assert.equal((await read())[0],'');
  await press('Control+z');assert.deepEqual(await read(),before);
  await p.setViewportSize({width:1300,height:900});
  await run(()=>agentWorkbench('patterns'));await click('Add to recipe');
  await click('Run recipe');await button('Save results').waitFor();
  assert.match(await desk.innerText(),/0 of 1 checks passed.*1 to review/);
  assert.match(await desk.innerText(),/5 possible exceptions/);
  await click('Sales!C3');
  assert.deepEqual(await run(()=>[a.x,a.y]),[2,2]);
  assert.deepEqual(request,[]);
});
