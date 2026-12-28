'use strict';
const fs=require('node:fs'),{join}=require('node:path'),{unzipSync}=require('fflate');
require('./harness.cjs')('Formula replacements · private literal and date history, locked factor, evidence and one verified edit',
async({p,run,press,assert,menu,go,openFile})=>{
  const desk=p.locator('.agent-workbench[open]'),btn=name=>desk.getByRole('button',{name,exact:true});
  const click=name=>btn(name).click({timeout:10000}),field=name=>desk.getByLabel(name,{exact:true});
  const save=async name=>{
    const wait=p.waitForEvent('download');await click(name);
    return fs.readFileSync(await (await wait).path());
  };
  const shot=async name=>{
    if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:join(process.env.AUDIT_OUT,'override-'+name+'.png')});
  };
  await p.waitForFunction(()=>window.khartoumReady);
  const files=await run(()=>[true,false].map(early=>{
    const s=sheet('Box',[[early?'1':'2',early?'=A1*2':'5',early?'6':'9','=DATE(2026,12,28)+B1+C1/24']]);
    s.styles.D1={numFmt:'yyyy-mm-dd hh:mm',format:'datetime'};s.widths={3:205};
    return toBase64(snapshotReportBytes({name:early?'Earlier':'Current',index:0,sheets:[s]}));
  }));
  const [earlier,current]=files.map(v=>Buffer.from(v,'base64'));
  await openFile('Later.xlsx',current);
  await p.waitForFunction(()=>book.name==='Later');
  const state=()=>run(()=>[valueAt(0,0),model.getCellContent(0,1,2),valueAt(2,0),model.getCellContent(0,1,4),+model.getCell(0,1,4).text-excelDate('2027-01-02')]);
  const initial=await state();assert.equal(initial[4],.375);
  await go('Box!D1');await menu('Review','Explain a change…');
  const permit=desk.getByRole('checkbox',{name:/Allow formula access/}),time=desk.getByRole('checkbox',{name:/Include date and time/});
  const replacement=desk.getByRole('checkbox',{name:/Test one formula replaced/});
  await replacement.check();await field('Baseline workbook').setInputFiles({name:'Earlier.xlsx',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',buffer:earlier});
  assert(!await replacement.isChecked());
  await permit.check();await time.check();await click('Explain change');
  await desk.locator('.problem').filter({hasText:/replaced/}).waitFor({timeout:35000});
  await permit.check();await time.check();await replacement.check();
  await desk.getByRole('checkbox',{name:/Require matching/}).check();
  await click('Explain change');
  await btn('Reach a target').waitFor({timeout:30000});
  assert.equal(await desk.locator('.ch-lead strong').innerText(),'+3d 03:00');
  assert.deepEqual(await desk.locator('.ch-row b').allTextContents(),['+2 days','+1 day','+03:00']);
  assert.deepEqual(await desk.locator('.ch-formula code').allTextContents(),['=A1*2','Typed number']);
  await shot('entry');
  assert.equal(await desk.getByRole('button',{name:/Review restoring/}).count(),0);
  await click('All combinations (8)');assert.equal(await desk.locator('.ch-body tbody button').count(),3);
  const request=JSON.parse(await save('Save recipe'));
  assert.deepEqual(request.steps[0].args,{address:'Box!D1',includeValues:true,includeCalendar:true,includeReplacement:true,requireSaved:true});
  await click('Reach a target');assert.equal(await desk.locator('.ch-choices input').count(),2);
  await field('Target result').fill('2027-01-02 06:00');await click('Find fewest edits');
  await btn('Review 1 edit').waitFor({timeout:25000});await shot('goal');
  assert.match(await desk.locator('.ch-answer').innerText(),/Box!C1/);
  const evidence=await save('Excel evidence');
  const xml=Object.entries(unzipSync(evidence)).filter(([k])=>k.endsWith('.xml')).map(([,v])=>Buffer.from(v).toString()).join('');
  assert.match(xml,/Typed number/);assert.doesNotMatch(xml,/A1\*2|DATE\(2026|Earlier\.xlsx|Later\.xlsx/);
  if(process.env.AUDIT_OUT)fs.writeFileSync(join(process.env.AUDIT_OUT,'ReplacementTarget.xlsx'),evidence);
  await click('Review 1 edit');await click('Run checks');assert.deepEqual(await state(),initial);
  await click('Apply 1 input');await desk.waitFor({state:'hidden'});
  assert.deepEqual(await state(),['2','5','6',initial[3],.25]);await press('Control+z');assert.deepEqual(await state(),initial);
  const out=await run(async()=>{
    const task={ticket:agentRevision(),signal:new AbortController().signal,guard:()=>{}};
    const version=(a,b,c,n)=>{
      const s=sheet('Box',[[a,b,c,'=DATE(2026,12,28)+IF(ISNUMBER(B1),B1,5)+C1/24']]);
      s.styles.D1={numFmt:'yyyy-mm-dd hh:mm',format:'datetime'};
      const example=changeBaselineFile({name:'Box',index:0,sheets:[s]},'Local');
      return {id:book._id,at:n,label:'Test',example};
    };
    const versions=[version('2','NEVER-SHOW','9',3),version('1','=A1*2','6',2)];
    const h=await inspectHistory(versions,'Box!D1',false,task,()=>{}),interval=h.intervals[0],item=interval.report.items[0];
    const explain=()=>explainInterval(interval,h.tab,item,false,task,()=>{},true);
    const {state}=await explain();
    const current=state.data.current;
    interval.later=version('2','NEVER-SHOW','4',4);
    let error;
    try{await explain()}catch(e){error=e.message}
    return [changeCalendarAddress(item),JSON.stringify(item),state.data.replacement,state.sources,
      state.data.canRestore,JSON.stringify(state.data).includes('NEVER-SHOW'),current,error];
  });
  assert(out[0]);assert.doesNotMatch(out[1],/NEVER|46\d\d\d|A1\*/);
  assert.deepEqual(out.slice(2,6),['removed',['=A1*2','Typed text'],false,false]);
  assert.match(out[7],/interval results changed/);assert.deepEqual(await state(),initial);
},{offline:true});
