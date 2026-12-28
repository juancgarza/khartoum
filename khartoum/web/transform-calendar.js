'use strict';
function transformSeriesFields(host,initial){
  const year=new Date().getUTCFullYear();
  const type=selectInput('Series type',[['dates','Calendar dates'],['numbers','Numbers']],initial?.series||'dates');
  const name=textInput('Column name',initial?.name||'Date');
  const first=textInput('Starting date',initial?.series==='dates'?transformText('d'+initial.start):year+'-01-01','date');
  first.min='1900-01-01';first.max='9999-12-31';
  const number=textInput('Starting number',initial?.series==='numbers'?initial.start:1,'number');
  const rows=textInput('Number of rows',initial?.count??(new Date(Date.UTC(year,1,29)).getUTCMonth()===1?366:365),'number');
  rows.min=0;rows.max=50000;
  const interval=textInput('Step size',initial?.delta??1,'number');
  number.step='any';
  const date=labelled('Starting date',[first]),start=labelled('Starting number',[number]);
  const review=element('small','');review.setAttribute('role','status');
  function read(){
    return validQuerySeries({series:type.value,name:name.value.trim(),count:rows.valueAsNumber,
      start:type.value==='dates'?excelDate(first.value,false):number.valueAsNumber,delta:interval.valueAsNumber});
  }
  function update(){
    const dates=type.value==='dates';
    date.hidden=!dates;start.hidden=dates;
    first.disabled=!dates;number.disabled=dates;interval.step=dates?'1':'any';
    try{
      const s=read();
      if(!s.count){review.textContent='Headers only';return}
      const offset=(s.count-1)*s.delta;
      if(dates){
        const last=s.start-(s.start>60?1:0)+offset;
        review.textContent=first.value+' → '+transformText('d'+(last>=60?last+1:last))+' · Step in days';
      }else review.textContent=s.start+' → '+(s.start+offset)+' · '+s.count.toLocaleString()+' rows';
    }catch(e){review.textContent=e.message}
  }
  type.onchange=()=>{
    if(['Date','Number'].includes(name.value))name.value=type.value==='dates'?'Date':'Number';
    update();
  };
  for(const el of [name,number,first,rows,interval])el.oninput=update;
  host.append(group(labelled('Series type',[type]),labelled('Column name',[name])),date,start,
    group(labelled('Number of rows',[rows]),labelled('Step size',[interval])),review,
    element('p','','Generate up to 50,000 rows locally. For a calendar, use 1 for daily dates or 7 for weekly dates. A negative step counts backwards.'));
  update();return read;
}
function transformDateFields(body,column,previous){
  const op=selectInput('Date operation',[...queryDateOperations],previous?.mode||'Year');
  const replace=checkBox('Replace original column',!!previous&&!previous.labels?.length);
  const week=selectInput('First day of week',queryWeekStarts.map((s,i)=>[String(i),s]),queryWeekModes.has(previous?.mode)?previous.count||0:0);
  const amount=textInput('Interval',previous?.mode?.startsWith('Add')?previous.count:1,'number');
  amount.min=-2958465;amount.max=2958465;
  const title=()=>queryDateOperations.get(op.value);
  const output=textInput('New column',previous?.labels?.[0]||title());
  const name=labelled('New column',[output]),day=labelled('First day of week',[week]),offset=labelled('Interval',[amount]);
  const note=element('p','');
  let prior=title();
  function paint(){
    if(output.value===prior)output.value=title();
    prior=title();
    name.hidden=replace.el.checked;
    day.hidden=!queryWeekModes.has(op.value);
    offset.hidden=!op.value.startsWith('Add');
    amount.disabled=offset.hidden;
    note.textContent=!offset.hidden?'Use a negative interval to move backwards. If the target month is shorter, the date stops at its last day.':
      op.value==='DayOfWeek'?'The first day of the week is zero.':
      op.value.startsWith('WeekOf')?'The week containing the first day of the period is week 1.':
      op.value.endsWith('Name')?'Month and weekday names use English.':'Choose dates or Excel date serials. Convert date text with Change type first.';
  }
  body.append(labelled('Date operation',[op]),day,offset,replace.row,name,note);
  op.onchange=replace.el.onchange=paint;paint();
  return ()=>{
    const count=!day.hidden?Number(week.value):offset.hidden?0:amount.valueAsNumber;
    if(!Number.isInteger(count)||Math.abs(count)>2958465)throw Error('Choose a whole interval within the date range.');
    return {mode:op.value,fields:[column.value],count,labels:replace.el.checked?[]:[output.value.trim()]};
  };
}
