'use strict';
const fs=require('node:fs');
require('./harness.cjs')('Calendar and number series, date calculations, M round trip and refresh',async({p,run,menu,assert,exportFile,openFile})=>{
  await run(()=>loadBook({name:'Dates',date1904:true,index:0,sheets:[sheet('Notes',[['Notes'],['Schedule']])]}));
  const editor=p.locator('.transform-editor[open]'),settings=p.locator('.query-settings[open]'),src=p.locator('.query-input[open]');
  const label=(root,name)=>root.getByLabel(name,{exact:true});
  const button=(root,name)=>root.getByRole('button',{name,exact:true}).click();
  const values=()=>editor.locator('tbody tr').evaluateAll(rows=>rows.map(row=>[...row.cells].slice(1).map(c=>c.textContent)));
  const ready=async (step=0)=>{
    await p.waitForFunction(n=>{
      const ui=document.querySelector('.transform-editor[open]');
      return ui?.querySelector('.query-result[aria-busy=false]')&&ui.querySelector('.query-stage.current-step button')?.ariaLabel.startsWith('Preview '+n+' ');
    },step);
    assert.equal(await editor.locator('.problem').innerText(),'');
  };
  const shot=async id=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-series-'+id+'.png'})};
  const add=async op=>{await label(editor,'Add column').selectOption('date');await label(settings,'Date operation').selectOption(op)};
  const apply=async index=>{await button(settings,'Add step');await ready(index)};
  await menu('Data','Get & Transform…');await ready();await button(editor,'Change source');
  await label(src,'Source type').selectOption('series');
  await label(src,'Starting date').fill('2024-02-28');await label(src,'Number of rows').fill('5');
  await shot('config');await button(src,'Use source');await src.waitFor({state:'detached'});await ready();
  assert.deepEqual((await values()).map(row=>row[0]),['2024-02-28','2024-02-29','2024-03-01','2024-03-02','2024-03-03']);
  await button(editor,'Select Date');
  await add('MonthName');await apply(1);
  await add('DayOfWeek');await label(settings,'First day of week').selectOption('1');await shot('week');await apply(2);
  await add('AddMonths');await label(settings,'Interval').fill('-1');await apply(3);
  await label(editor,'Add column').selectOption('duplicate');await label(settings,'New column').fill('Quarter');await apply(4);
  await add('QuarterOfYear');await label(settings,'Column').selectOption('Quarter');
  await label(settings,'Replace original column').check();await apply(5);
  assert.deepEqual(await values(),[
    ['2024-02-28','February','2','2024-01-28','1'],['2024-02-29','February','3','2024-01-29','1'],
    ['2024-03-01','March','4','2024-02-01','1'],['2024-03-02','March','5','2024-02-02','1'],
    ['2024-03-03','March','6','2024-02-03','1']
  ]);
  await shot('preview');await button(editor,'Advanced M');
  const advanced=p.locator('.query-advanced[open]'),text=await label(advanced,'Power Query M expression').inputValue();
  for(const word of ['List.Dates','Date.ToText','Day.Monday','Date.AddMonths','Table.DuplicateColumn','Date.QuarterOfYear'])assert(text.includes(word),word);
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Calendar.pq',text);
  await button(advanced,'Apply steps');await ready(5);
  await label(editor,'Load to').selectOption('table');await label(editor,'Query name').fill('CalendarDays');
  await button(editor,'Load');await editor.waitFor({state:'detached'});
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Calendar.xlsx',bytes);
  await openFile('Calendar.xlsx',bytes);await p.waitForFunction(()=>book.name==='Calendar');
  const checks=await run(async()=>{
    const inspect=()=>transformFromRange({kind:'range',ref:'CalendarDays[#All]'}).cells.slice(5,10);
    const saved=inspect();await refreshQueries(book.sheets);
    return [book.date1904,book.transforms[0].plan.source.kind,saved,inspect()];
  });
  const feb=['d45351','sFebruary','n3','d45320','n1'];
  assert.deepEqual(checks,[true,'series',feb,feb]);
  const result=await run(async()=>{
    const run=async text=>{
      const plan=compileQueryText(text),session=transformationSession(),v=await session.run(plan);
      const again=await session.run(compileQueryText(writeQuery(plan)));
      if(JSON.stringify(again)!==JSON.stringify(v))throw Error('Changed on export.');
      return v;
    };
    const table=list=>'Table.FromList('+list+', Splitter.SplitByNothing(), {"Date"})';
    const input=table('List.Dates(#date(2024,1,31), 2, #duration(1,0,0,0))');
    const sequence=await run(table('List.Numbers(5.5,4,-0.5)'));
    const plan={source:compileQueryText(input).source,steps:[...queryDateOperations.keys()].map(mode=>({
      op:'date',mode,fields:['Date'],labels:[mode],count:queryWeekModes.has(mode)||mode.startsWith('Add')?1:0
    }))};
    const generated=writeQuery(plan),outputs=await run(generated),width=outputs.columns.length;
    if(outputs.cells.some(x=>x.startsWith('e')))throw Error('Date calculation error');
    const invalid=[];
    for(const list of ['List.Dates(#date(1900,2,29),1,#duration(1,0,0,0))','List.Numbers(3,50001)',
      'List.Dates(#date(9999,12,31),2,#duration(1,0,0,0))','List.Dates(#date(2024,1,1),3,#duration(0,3,0,0))']){
      try{compileQueryText(table(list));invalid.push(false)}catch{invalid.push(true)}
    }
    return {numbers:sequence.cells,invalid,generated,row:Object.fromEntries(outputs.columns.map((key,i)=>[key,outputs.cells[i]])),width};
  });
  assert.deepEqual(result.numbers,['n5.5','n5','n4.5','n4']);assert.deepEqual(result.invalid,[true,true,true,true]);
  assert.equal(result.width,27);
  for(const [col,expected] of Object.entries({DayOfWeek:'n2',DayOfYear:'n31',AddMonths:'d45351',ShortMonthName:'sJan',
    StartOfYear:'d45292',DayOfWeekName:'sWednesday',EndOfQuarter:'d45382',WeekOfMonth:'n5'}))assert.equal(result.row[col],expected,col);
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/AllDates.pq',result.generated);
  // Independent proleptic Gregorian reference including the 1900 and
  // 2100 century boundaries, different week starts and descending dates.
  const civil=await run(async()=>{
    const session=transformationSession(),out=[];
    for(const [start,count,delta,first] of [[1,460,1,0],[36400,1200,1,1],[74000,1600,-1,4]]){
      const fields=['DayOfWeek','WeekOfMonth','WeekOfYear','DayOfYear','DaysInMonth','QuarterOfYear','AddMonths'];
      const frame=await session.run({source:{kind:'series',series:'dates',name:'Date',start,count,delta},
        steps:fields.map(mode=>({op:'date',mode,count:mode==='AddMonths'?1:first,fields:['Date'],labels:[mode]}))});
      out.push({start,first,delta,rows:transformRows(frame)});
    }
    return out;
  });
  const epoch=Date.UTC(1899,11,31),ms=86400000;
  const serial=t=>'d'+((t-epoch)/ms+(t>=Date.UTC(1900,2,1)?1:0));
  for(const {start,first,delta,rows} of civil)for(const [i,row] of rows.entries()){
    const t=epoch+(start-Number(start>60)+delta*i)*ms,d=new Date(t);
    const y=d.getUTCFullYear(),m=d.getUTCMonth(),jan=Date.UTC(y,0,1);
    const weekday=t=>(new Date(t).getUTCDay()+7-first)%7;
    const week=start=>1+Math.floor(((t-start)/ms+weekday(start))/7);
    const length=month=>new Date(Date.UTC(y,month+1,0)).getUTCDate();
    assert.deepEqual(row,[serial(t),...[weekday(t),week(Date.UTC(y,m,1)),week(jan),(t-jan)/ms+1,
      length(m),1+Math.floor(m/3)].map(v=>'n'+v),serial(Date.UTC(y,m+1,Math.min(d.getUTCDate(),length(m+1))))]);
  }
  await p.setViewportSize({width:390,height:780});
  await menu('Data','Get & Transform…');await ready();await button(editor,'Change source');
  await label(src,'Source type').selectOption('series');await label(src,'Series type').selectOption('numbers');
  await label(src,'Starting number').fill('4');await label(src,'Number of rows').fill('3');await label(src,'Step size').fill('-0.25');
  await shot('phone');await button(src,'Use source');await src.waitFor({state:'detached'});await ready();
  assert.deepEqual(await values(),[['4'],['3.75'],['3.5']]);
});
