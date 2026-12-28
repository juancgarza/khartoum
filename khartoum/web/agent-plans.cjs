'use strict';
const fs=require('node:fs');
require('./harness.cjs')('Immutable previews, stale proposals, validation, mixed inputs and one-step rollback',
async({run,p,go,press,assert,menu,openFile,exportFile})=>{
  const desk=p.locator('.agent-workbench[open]');
  const button=name=>desk.getByRole('button',{name,exact:true});
  const click=label=>button(label).click();
  const message=()=>desk.locator('.problem').textContent();
  const snapshot=()=>run(()=>[serializeBook(),undo.length]);
  const plan=()=>run(()=>agentSession().call('preview_inputs',{
    edits:[{address:'Sales!B2',value:4},{address:'Price list!A2',value:7.5},{address:'Tax!A1',value:false}],
    watch:['Sales!C2','Sales!D2']
  }).proposal);
  const open=async data=>{
    await menu('Review','Agent workbench…');await click('Review proposal');
    await desk.getByLabel('Proposal JSON').fill(JSON.stringify(data));await click('Check proposal');
  };
  const values=()=>run(()=>[raw(1,1),valueAt(2,1),valueAt(3,1),book.sheets[1].rows[1][0],book.sheets[2].rows[0][0]]);
  const setup=()=>run(()=>{
    const s=sheet('Sales',[['Product','Units','Total','Charged'],['Lens','2',"=B2*'Price list'!A2",'=IF(Tax!A1,C2*1.1,C2)']]);
    s.validations=[{kind:'whole',range:[1,1,1,1],op:'between',first:'1',second:'12',allowBlank:false}];
    const rates=sheet('Price list',[['Price'],['10']]);
    rates.styles.A2={locked:false};rates.protection={sheet:true};
    loadBook({name:'Quotation',index:0,sheets:[s,rates,sheet('Tax',[['TRUE']])]});
    select(1,1);
  });
  await setup();const baseline=await snapshot(),before=await values(),valid=await plan();
  assert.deepEqual(before,['2','20','22','10','TRUE']);
  assert.deepEqual(await snapshot(),baseline);
  const guards=await run(valid=>{
    const results=[];
    for(const mutate of [
      p=>p.format='script',p=>p.workbook='Other',p=>p.apply=true,p=>p.commands=['save'],
      p=>p.edits[0].to='=A1+1',p=>p.edits[0].to='5',p=>p.edits[0].to=true,
      p=>p.edits[0].from=0,p=>p.edits[0].to=29,p=>p.edits[0].path='x',
      p=>p.edits[0].address='Sales!C2',p=>p.edits[0].address='Sales!A1',
      p=>p.edits[0].address='Sales!XFE3',p=>p.edits.push({...p.edits[0]}),
      p=>p.watch=[],p=>p.watch[0].from.value=30,p=>p.watch[0].to.value=600,
      p=>p.watch[0].to.type='formula',p=>p.watch.push({...p.watch[0]}),
      p=>p.watch[0].to.unknown=true,p=>p.edits=Array(13).fill({address:'Sales!B2',to:4}),
      p=>p.edits[1].address="'Price list'!A1"
    ]){
      const next=structuredClone(valid);mutate(next);
      try{reviewAgentPlan(next);results.push('accepted')}catch(e){results.push(e.message)}
    }
    return results;
  },valid);
  assert.equal(guards.length,22);assert(!guards.includes('accepted'));
  assert.deepEqual(await snapshot(),baseline);
  await open({...valid,apply:true});
  assert.match(await message(),/no longer matches/);assert.equal(await button('Apply 3 inputs').count(),0);
  await press('Escape');await open(valid);assert.equal(await message(),'');
  await click('Apply 3 inputs');await desk.waitFor({state:'detached'});
  assert.deepEqual(await values(),['4','30','30','7.5','FALSE']);
  assert.equal((await snapshot())[1],baseline[1]+1);
  await press('Control+z');assert.deepEqual(await values(),before);
  await press('Control+y');assert.deepEqual(await values(),['4','30','30','7.5','FALSE']);
  await press('Control+z');await open(valid);
  await run(()=>writeCells(()=>set(1,1,'6')));
  await click('Apply 3 inputs');
  assert.match(await message(),/workbook changed|no longer matches/);
  assert.deepEqual(await values(),['6','60','66','10','TRUE']);await press('Escape');
  await setup();
  const rollback=await run(plan=>{
    const view=reviewAgentPlan(plan),start=undo.length,real=freshModel;
    let message;
    try{
      // Mimic a source changing after the preview but during commit.
      freshModel=(...args)=>{
        const m=real(...args);
        if(raw(1,1)==='4')m.getCell(0,2,3).text='different';
        return m;
      };
      applyAgentPlan(view);
    }catch(e){message=e.message}
    finally{freshModel=real}
    return [message,undo.length-start];
  },valid);
  assert.match(rollback[0],/rolled back/);assert.equal(rollback[1],0);
  assert.deepEqual(await values(),before);
  await run(()=>loadBook({name:'Errors',index:0,sheets:[sheet('Data',[['2','=6/A1','=NOW()']])]}));
  const danger=await run(()=>agentSession().call('preview_inputs',{
    edits:[{address:'Data!A1',value:0}],watch:['Data!B1','Data!C1']
  }).proposal);
  await open(danger);assert.equal(await message(),'');
  assert(await button('Apply 1 input').isDisabled());
  await desk.getByLabel('I’ve reviewed the new errors').check();
  await click('Apply 1 input');await desk.waitFor({state:'detached'});
  assert.deepEqual(await run(()=>[raw(0,0),valueAt(1,0)]),['0','#DIV/0!']);
  await press('Control+z');assert.equal(await run(()=>valueAt(1,0)),'3');
  await run(()=>loadBook({name:'Dates',index:0,sheets:[sheet('Date inputs',[['=DATEVALUE("28/02/2024")','=42']])],dateOrder:'DMY'}));
  const bytes=await exportFile('Excel workbook (.xlsx)');
  await openFile('Dates.xlsx',bytes);await p.waitForFunction(()=>book.importKind==='xlsx');
  await run(()=>{book.dateOrder='MDY';compute()});
  const record=await snapshot();await go('A1');
  await menu('Review','Agent workbench…');await click('Check date settings');
  const table=desk.getByRole('table',{name:'Saved Excel values'});
  await table.waitFor();
  const rows=await table.locator('tbody tr').evaluateAll(rows=>rows.map(r=>Array.from(r.cells,x=>x.textContent)));
  const languages=['EN','ES','FR','DE','IT','PT','KO','JA','ZH','SV'];
  const settings=languages.flatMap(name=>['MDY · '+name,'DMY · '+name]);
  assert.deepEqual(rows.map(([setting])=>setting.replace(' (current)','')).sort(),settings.sort());
  assert.deepEqual(rows[0],['MDY · EN (current)','1','—','—','2']);
  assert.deepEqual(rows[1],['DMY · EN','2','1','0','2']);
  if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:process.env.AUDIT_OUT+'/workbench-dates.png'});
  await press('Escape');assert.deepEqual(await snapshot(),record);
  assert.equal(await run(()=>model.dateOrder),'MDY');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Agent-dates.xlsx',bytes);
});
