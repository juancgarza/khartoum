'use strict';
const Excel=require('exceljs');
require('./harness.cjs')('Suggest date settings from original visible results, review changes, skip mixed and unstable cases',
async({p,run,openFile,press,menu,click,assert})=>{
  const bookState=()=>run(()=>[serializeBook(),undo.length,redo.length,model.dateOrder,model.calendarLanguage]);
  const create=async(name,rows)=>{
    const wb=new Excel.Workbook(),tab=wb.addWorksheet('Bookings'),hidden=wb.addWorksheet('Cut',{state:'hidden'});
    tab.addRow(['When','Month','Calendar']);
    for(const [text,result,label] of rows){
      const y=tab.rowCount+1;
      tab.addRow([text,{formula:'MONTH(DATEVALUE(A'+y+'))',result},
        {formula:'TEXT(DATE(2024,1,1),"mmmm")',result:label}]);
    }
    hidden.getCell('E1').value={formula:'123',result:'sealed ='};
    tab.addRow(['Hidden',{formula:'MONTH(DATEVALUE("01/02/24"))',result:1}]).hidden=true;
    tab.getCell('D2').value={formula:'"other"',result:'saved-only test'};
    tab.getColumn(4).hidden=true;
    await openFile(name+'.xlsx',await wb.xlsx.writeBuffer());
    await p.waitForFunction(name=>book.name===name,name);
  };
  const report=p.getByRole('dialog',{name:'Excel compatibility'});
  const desk=p.locator('.agent-workbench[open]'),dates=p.getByRole('dialog',{name:'Date & region'});
  const score=desk.getByRole('table',{name:'Saved Excel values'});
  const action=name=>desk.getByRole('button',{name,exact:true}).click();
  const compare=()=>run(()=>agentSession().call('check_excel',{suggestDates:true,limit:2}));
  const shot=async name=>{if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:process.env.AUDIT_OUT+'/agent-dates-'+name+'.png'})};
  await create('Day first',[['03/08/2025',8,'enero'],['02/07/2025',7,'enero']]);
  const before=await bookState(),data=await compare(),r=data.dateReview;
  assert.equal(r.reason,'suggested');assert.equal(r.alternatives.length,19);
  assert.deepEqual(r.suggestion,{calendar:'es',dateOrder:'DMY',checked:4,matched:4,improved:4,regressed:0});
  assert.deepEqual(r.bestGains.map(item=>item.address),['Bookings!B2','Bookings!C2']);
  assert.doesNotMatch(JSON.stringify(data),/sealed|saved-only|DATEVALUE|Bookings![DC]4|Cut|enero|January/);
  assert.deepEqual(await bookState(),before);
  const invalid=await run(()=>{
    const s=agentSession(),bad={suggestDates:true,dateOrder:'DMY'};
    return [()=>s.call('check_excel',bad),()=>s.recipes.validate({format:s.recipes.format,steps:[{tool:'check_excel',args:bad}]}),
      ()=>s.call('check_excel',{suggestDates:'yes'})].map(fn=>{try{fn();return false}catch(e){return e instanceof WorkbookToolError}});
  });
  assert.deepEqual(invalid,[true,true,true]);
  await p.click('#file');await click('Workbook import…');await click('Review saved results');
  await report.getByRole('button',{name:'Recheck'}).click();
  await report.getByRole('button',{name:'Compare date settings…'}).click();await score.waitFor();
  assert.match(await desk.innerText(),/Day first · Español would match 4 of 4/);await shot('combined');
  await action('Review suggestion…');
  assert.equal(await dates.getByLabel('Calendar language').inputValue(),'es');
  assert.equal(await dates.getByLabel('Text date order').inputValue(),'DMY');
  assert.deepEqual(await bookState(),before);
  await press('Escape');assert.deepEqual(await bookState(),before);
  await menu('Review','Agent workbench…');await action('Check date settings');await score.waitFor();
  await action('Review suggestion…');
  await dates.getByRole('button',{name:'Recalculate'}).click();await report.waitFor();
  assert.deepEqual((await bookState()).slice(1),[before[1]+1,0,'DMY','es']);
  assert.equal((await compare()).dateReview.reason,'no_gain');
  await press('Escape');await press('Control+z');assert.deepEqual((await bookState())[0],before[0]);
  await menu('Review','Agent workbench…');await action('Recipes');
  await desk.getByLabel('Check to add').selectOption('check_excel');
  await desk.getByLabel('Compare date settings').check();await desk.getByLabel('Require current Excel results to match').check();
  await action('Add step');await action('Run recipe');
  await desk.getByText(/Day first · Español would match 4 of 4/).waitFor();
  assert.match(await desk.innerText(),/0 of 4 checks passed · 4 to review/);
  await press('Escape');
  const loss=await run(()=>{
    writeCells(()=>set(1,1,'8'));
    const a=agentSession().call('check_excel',{requireMatch:true});
    return [a.checked,a.failed,a.differences[0]];
  });
  assert.deepEqual(loss,[4,4,{address:'Bookings!B2',kind:'Formula lost'}]);
  await create('Mixed',[['03/08/24',8,'January'],['01/09/24',9,'January'],['01/08/24',1,'January']]);
  const mixed=(await compare()).dateReview;
  assert.equal(mixed.reason,'regression');assert.equal(mixed.suggestion,null);
  assert.deepEqual(mixed.bestLosses,[{address:'Bookings!B4',kind:'Value'}]);
  await p.setViewportSize({width:340,height:680});
  await run(()=>agentWorkbench('dates'));await score.waitFor();
  assert.match(await desk.innerText(),/would also lose existing matches/);
  assert(await desk.evaluate(e=>e.scrollWidth<=e.clientWidth+1));await shot('mixed');
  await action('Bookings!B4');assert.equal(await p.inputValue('#address'),'B4');
  await create('Two calendars',[['01/02/24',1,'enero'],['02/03/24',2,'janvier']]);
  const tie=(await compare()).dateReview;
  assert.equal(tie.reason,'tie');assert.equal(tie.suggestion,null);
  const swedish=await run(()=>{
    const make=()=>({name:'Bok',index:1,calendarLanguage:'sv',sheets:[
      sheet('First',[['99']]),sheet('Second',[['7','=INDIRECT("!R1C1",0)','=TEXT(44926,"ÅÅÅÅ-MM-DD")'],
        ['=INDIRECT("!A1")','=TEXT(44926.625,"dddd d mmmm tt:mm")']])]});
    loadBook(make());
    const data=excelBytes(),reopen=()=>fromExcel(data,'Bok',true);
    loadBook(reopen());
    const current=agentSession().call('check_excel',{requireMatch:true});
    const saved=[book.calendarLanguage,current.checked,current.matched,model.results[1].cells.get(2).text];
    const english=reopen();
    delete english.calendarLanguage;
    loadBook(english);
    const api=agentSession({formulas:true});
    const trial=api.call('check_excel',{suggestDates:true});
    const inquiry=api.call('investigate',{testDates:true});
    const dateStep=inquiry.trail.find(s=>s.action==='dates');
    if(inquiry.lead!=='dates'||dateStep?.result.suggestion?.calendar!=='sv')throw Error('Missing Swedish trial');
    if(api.call('investigate').trail.some(s=>s.action==='dates'))throw Error('Date trial without permission');
    return [saved,trial.matched,trial.dateReview.suggestion,model.calendarLanguage];
  });
  assert.deepEqual(swedish,[['sv',4,4,'2022-12-31'],2,
    {calendar:'sv',dateOrder:'MDY',checked:4,matched:4,improved:2,regressed:0},'en']);
  const hints=await run(()=>[
    '=TEXT(44926,"ÅÅÅÅ-MM-DD")','=TEXT(IF(A1,1,2),"ddd")',
    '=IF("🗓"=A1,TEXT(1,"0.0"),TEXT(A1,"mmmm"))',
    '=TEXT(1,"0.00")','=TEXT(1,"0"" months""")','=TEXT(1,"0\\d")',
    '=TEXT(1,"[Red]0.00")','=TEXT(1,A1)','=A1&"TEXT(1,""yyyy"")"',
    "='Tab'!TEXT(A1,\"dddd\")"
  ].map(s=>!!issueHints(s).calendar));
  assert.deepEqual(hints,[true,true,true,false,false,false,false,false,false,false]);
  const held=await run(()=>{
    loadBook({name:'Manual',index:0,calculation:{...calculationDefaults,mode:'manual',onSave:false},sheets:[sheet('Sale',[['7','=A1*2']])]});
    loadBook(fromExcel(excelBytes(),'Reopened',true));writeCells(()=>set(0,0,'8'));
    const s=agentSession().call('check_excel',{suggestDates:true});
    let blocked=false;
    try{agentSession().call('check_excel',{requireMatch:true})}catch(error){blocked=error instanceof WorkbookToolError}
    return [s.held,s.checked,s.dateReview.reason,model.pendingCalculation?.size,blocked];
  });
  assert.deepEqual(held,[1,0,'pending',1,true]);
  const unstable=await run(()=>{
    loadBook({name:'Control',index:0,sheets:[sheet('Control',[['=42']])]});
    loadBook(fromExcel(excelBytes(),'Reopened',true));
    model.results[0].cells.get(0).text='32';
    const s=agentSession().call('check_excel',{suggestDates:true});
    return [s.dateReview.reason,s.dateReview.suggestion,model.results[0].cells.get(0).text];
  });
  assert.deepEqual(unstable,['unstable',null,'32']);
},{offline:true});
