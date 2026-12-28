'use strict';
const fs=require('node:fs'),{join}=require('node:path');
require('./harness.cjs')('Calendar comparisons · 1904 Excel receipts, elapsed effects, date target, exports, replay, Apply and Undo',
async({p,run,press,assert,menu,go,openFile})=>{
  const desk=p.locator('.agent-workbench[open]'),btn=name=>desk.getByRole('button',{name,exact:true});
  const click=name=>btn(name).click({timeout:10000}),field=name=>desk.getByLabel(name,{exact:true});
  const save=async name=>{
    const wait=p.waitForEvent('download');await click(name);
    return fs.readFileSync(await (await wait).path());
  };
  const shot=async name=>{
    if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:join(process.env.AUDIT_OUT,'calendar-'+name+'.png')});
  };
  await p.waitForFunction(()=>window.khartoumReady);
  const reads=[];p.on('request',r=>{if(/^https?:/.test(r.url()))reads.push(r.url())});
  const files=await run(()=>[true,false].map(early=>{
    const s=sheet('Stage',[[early?'1':'2',early?'6':'9','=A1+B1/24']]);
    s.styles.C1={numFmt:'yyyy-mm-dd hh:mm',format:'datetime'};
    s.widths={2:204};
    return toBase64(snapshotReportBytes({name:early?'Earlier':'Current',index:0,sheets:[s],date1904:true}));
  }));
  const [before,after]=files.map(v=>Buffer.from(v,'base64'));
  await openFile('Current.xlsx',after);
  await p.waitForFunction(()=>book.name==='Current'&&book.date1904);
  const state=()=>run(()=>[valueAt(0,0),valueAt(1,0),valueAt(2,0),model.getCellContent(0,1,3)]);
  const init=await state();assert.deepEqual(init,['2','9','2.375','=A1+B1/24']);
  await go('Stage!C1');await menu('Review','Explain a change…');
  const permit=desk.getByRole('checkbox',{name:/Allow formula access/}),time=desk.getByRole('checkbox',{name:/Include date and time/});
  const chosen={name:'Earlier.xlsx',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',buffer:before};
  await time.check();await permit.check();await field('Baseline workbook').setInputFiles(chosen);
  assert(!await time.isChecked());assert(!await permit.isChecked());
  await permit.check();await click('Explain change');
  await desk.getByText(/visible numeric formula/).waitFor({timeout:25000});
  await permit.check();await time.check();await desk.getByRole('checkbox',{name:/Require matching/}).check();
  await click('Explain change');await btn('Reach a target').waitFor({timeout:30000});
  const heading=desk.locator('.ch-lead');
  assert.match(await heading.innerText(),/1904-01-02 06:00 → 1904-01-03 09:00/);
  assert.equal(await heading.locator('strong').innerText(),'+1d 03:00');
  assert.deepEqual(await desk.locator('.ch-row b').allTextContents(),['+1 day','+03:00']);
  await shot('results');
  const recipe=JSON.parse(await save('Save recipe'));
  assert.deepEqual(recipe.steps,[{tool:'explain_change',args:{address:'Stage!C1',includeValues:true,includeCalendar:true,requireSaved:true}}]);
  const report=await save('Excel report');
  await click('Reach a target');assert.equal(await field('Target result').inputValue(),'1904-01-02 06:00');
  await field('Target result').fill('1904-02-30');await click('Find fewest edits');
  assert.match(await desk.locator('.problem').innerText(),/YYYY/);
  await field('Target result').fill('1904-01-03 06:00');await click('Find fewest edits');
  await btn('Review 1 edit').waitFor({timeout:30000});
  assert.match(await desk.locator('.ch-answer').innerText(),/1904-01-03 06:00/);
  await shot('target');
  const target=await save('Excel evidence');
  for(const [i,bytes] of [report,target].entries()){
    if(process.env.AUDIT_OUT)fs.writeFileSync(join(process.env.AUDIT_OUT,'Calendar'+(i?'Target':'Report')+'.xlsx'),bytes);
    const info=await run(raw=>{
      const copy=fromExcel(fromBase64(raw),'Report'),calc=revisionWorkbook(copy).calc;
      const grid=copy.sheets.findIndex(s=>s.name==='Trials'),totals=copy.sheets.findIndex(s=>s.name==='Contributions');
      const at=(i,row,col)=>calc.getCell(i,row,col).text;
      return [copy.date1904,at(grid,6,4),at(grid,9,5),at(totals,10,2),at(totals,10,3),
        copy.sheets[grid].styles.D6.numFmt,
        calc.results.some(r=>[...r.cells.values()].some(c=>c.type===16)),
        ...(grid===4?[at(0,6,8),at(0,6,9),copy.sheets[0].styles.H6.numFmt]:[])];
    },bytes.toString('base64'));
    const mask='yyyy-mm-dd hh:mm:ss';
    assert.deepEqual(info,[true,'1.25','2.375','1.25','2.375',mask,false,...(i?['2.25','Matches',mask]:[])]);
  }
  await p.setViewportSize({width:390,height:844});await shot('mobile');
  assert(await desk.locator('.aw-view').evaluate(e=>e.scrollWidth<=e.clientWidth+2));
  await p.setViewportSize({width:1320,height:884});
  await click('Review 1 edit');assert(await btn('Apply 1 input').isDisabled());
  await click('Run checks');assert.deepEqual(await state(),init);
  await click('Apply 1 input');await desk.waitFor({state:'hidden'});
  assert.deepEqual(await state(),['2','6','2.25',init.at(-1)]);
  await press('Control+z');assert.deepEqual(await state(),init);
  const labels=await run(()=>{
    const d={resultType:'date',dateSystem:'1900'},t={resultType:'time',dateSystem:'1900'};
    return [changeCalendarEntry(d,60),changeCalendarEntry(t,1.25),changeCalendarLabel(t,-.25,true),changeCalendarEntry(d,1e-12),
      changeCalendarEntry(t,1/864000000),changeCalendarEntry(t,1/86400)];
  });
  assert.deepEqual(labels,['1900-02-29','30:00','−06:00','1e-12',String(1/864000000),'00:00:01']);
  assert.deepEqual(reads,[]);
},{offline:true});
