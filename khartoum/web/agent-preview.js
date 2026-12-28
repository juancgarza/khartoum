'use strict';
// All tools stop at simulation. The sheet has a separate, human-operated
// review path. Never execute an expression supplied by the caller.
const agentPlanType='khartoum.proposal/v1';
// The workbook binding changes synchronously for the duration of the trial.
// Never hold a temporary binding across a worker call or an event-loop turn.
function withAgentWorkbook(copy,calculation,read){
  const original=book,actual=model,display=values;
  try{book=copy;model=calculation;values=[];return read()}
  finally{book=original;model=actual;values=display}
}

function agentCheckCalc(){
  agentRequire(model.calculationMode==='auto'&&!model.pendingCalculation?.size,
    'Recalculate in automatic mode before running a scenario.');
  agentRequire(!groupedSheets().length,'Ungroup worksheets before running a scenario.');
}
function agentLiteralSlot(scope,address){
  return agentScalarSlot(scope,address,false);
}
// A private comparison can test a definition in the exact same position.
// The input and proposal paths always require a literal slot.
function agentScalarSlot(scope,address,formula){
  const point=scope.point(address),{i,x,y}=point,s=book.sheets[i],key=ref(x,y);
  const source=s.rows[y]?.[x]??'',cell=model.getCell(i,y+1,x+1);
  const table=tableAt(x,y,s),merge=s.merges?.find(area=>inRect(x,y,area));
  const linked=s.workbookSource?.areas?.some(area=>inRect(x,y,area))||
    s.query&&x<s.query.width&&y<s.query.height;
  const derived=table&&(table.queryName||!inRect(x,y,tableBody(table))||table.columns[x-table.range[0]].formula);
  agentRequire(editableCell(s,x,y)&&!linked&&!derived&&!s.pictures?.[key]&&!s.runs?.[key]&&!s.readings?.[key]&&
    (!merge||x===merge[0]&&y===merge[1])&&!pivotAt(x,y,i)&&!s.whatIf?.some(entry=>inRect(x,y,whatIfBody(entry)))&&
    model.getCellArrayStructure(i,y+1,x+1)==='SingleCell'&&inputText(source).startsWith('=')===formula,
    'Choose an editable input outside formulas, arrays, report outputs and locked cells.');
  return {point,cell,source};
}
function agentSerialType(kind){
  return kind==='d'||kind==='t'?{resultType:kind==='d'?'date':'time',dateSystem:book.date1904?'1904':'1900'}:null;
}
function agentInput(scope,address,value,calendar){
  const {point,cell,source}=agentLiteralSlot(scope,address),{i,x,y}=point;
  const raw=transformCell(book,model,i,x,y),typed=agentSerialType(raw[0]);
  // A serial has a different meaning in each epoch. Never reinterpret a
  // plain number as a date, including on replay in a different workbook.
  if(typed||calendar){
    agentRequire(typed&&calendar?.resultType===typed.resultType&&calendar.dateSystem===typed.dateSystem,
      'Specify the existing date or time input type and its Excel date system.');
    if(typed.resultType==='date')agentRequire(value>=0&&value<2958466-excelOffset(),'Choose a valid date in this Excel date system.');
    changeCell(scope,point);
  }
  const numericCell=cell?.type===1&&Number.isFinite(+cell.text)&&
    /^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?%?$/i.test(source.trim())&&(raw[0]==='n'||!!typed);
  const logical=cell?.type===4&&/^(?:true|false)$/i.test(source.trim());
  agentRequire(numericCell&&Number.isFinite(value)||logical&&typeof value==='boolean',
    'Use an existing number or logical input and keep its type.');
  const before=logical?cell.text==='TRUE':+cell.text;
  if(numericCell&&model.precisionAsDisplayed){
    // A proposal only records the effective "from" value. Do not let it
    // replace a more precise literal which would be lost on replay.
    const literal=source.trim();
    agentRequire((literal.endsWith('%')?Number(literal.slice(0,-1))/100:Number(literal))===before,
      'This input has extra digits. Switch to full precision before proposing an edit.');
  }
  let text=String(value).toUpperCase();
  if(numericCell&&source.trim().endsWith('%')&&Number.isFinite(value*100))text=String(value*100)+'%';
  return {...point,before,value,text,...(typed?{calendar:typed}:{})};
}
function agentWatch(scope,addresses){
  const points=addresses.map(v=>scope.point(v));
  agentRequire(new Set(points.map(p=>p.id)).size===points.length,'Watch a cell only once.');
  return points;
}
function agentTrial(scope,entries,watch){
  return finishWorkbookSteps(agentTrialSteps(scope,entries,watch),agentCalculateStep);
}
function agentCalculateStep({copy,trial,now}){
  withAgentWorkbook(copy,trial,()=>trial.calculate(now));
  return trial;
}
function* agentTrialSteps(scope,entries,watch,phase){
  agentCheckCalc();
  const edits=entries.map(e=>agentInput(scope,e.address,e.value,e.calendar));
  agentRequire(new Set(edits.map(p=>p.id)).size===edits.length,'Change an input only once per proposal.');
  const trial=trialModel(edits.map(p=>p.i));
  for(const {i,x,y,text} of edits)trial.setUserInput(i,y+1,x+1,text);
  const test=yield {trial,copy:book,now:model.lastCalculation,operation:'Checking proposed inputs',phase};
  const checks=[];
  for(const p of edits){
    const {i,x,y,text:v}=p,s=book.sheets[i],rule=validationAt(x,y,s),options=sheetCellStyle(s,x,y).choices;
    if(rule)checks.push({i,x,y,v,rule});
    else if(options?.length)agentRequire(options.includes(v),'This value is outside the dropdown options.');
    const actual=agentValue(p,test).value;
    if(p.calendar){
      const result=withAgentWorkbook(book,test,()=>changeCell(scope,p));
      agentRequire(result.raw[0]===(p.calendar.resultType==='date'?'d':'t')&&actual===p.value,
        'The edit changed the date or time type or serial.');
    }
    agentRequire(actual===p.value||!test.precisionAsDisplayed&&typeof actual==='number'&&typeof p.value==='number'&&
      Math.abs(actual-p.value)<=1e-14*Math.max(Math.abs(actual),Math.abs(p.value)),
      'The entered value could not be represented without a change of type or precision.');
  }
  agentRequire(!validationResults(checks,test).length,'The proposed inputs fail worksheet data validation.');
  const outputs=agentWatchedResults(scope,test,watch);
  return {test,edits,outputs};
}
function agentWatchedResults(scope,test,watch){
  return watch.map(point=>{
    agentRequire(scope.visible(point.i,point.x,point.y,test),'A watched cell would be filtered out.');
    const before=agentValue(point),after=agentValue(point,test);
    agentRequire(!before.clipped&&!after.clipped,'Watch results of at most 160 characters.');
    return {address:point.address,before,after};
  });
}
function agentDiff(scope,test,limit=12,omit=null){
  const sample=[];
  let changed=0,newErrors=0,clearedErrors=0;
  for(const i of scope.tabs()){
    const left=model.results[i].cells,right=test.results[i].cells;
    function compare(key,before,after){
      if(before?.type===after?.type&&before?.text===after?.text)return;
      const x=key%maxCols,y=Math.floor(key/maxCols);
      if(!scope.visible(i,x,y,test))return;
      changed++;
      if(after?.type===16&&before?.type!==16)newErrors++;
      if(before?.type===16&&after?.type!==16)clearedErrors++;
      if(sample.length<limit&&(!omit||!omit(i,x,y))){
        const p=scope.at(i,x,y);
        sample.push({address:p.address,before:agentValue(p),after:agentValue(p,test)});
      }
    }
    for(const [key,c] of left)compare(key,c,right.get(key));
    for(const [key,c] of right)if(!left.has(key))compare(key,undefined,c);
  }
  return {changed,newErrors,clearedErrors,...(limit?{sample}:{})};
}
function agentWarnings(scope){
  const linked=scope.tabs().some(i=>{
    const s=book.sheets[i];
    return s.query||s.workbookSource||s.tables?.some(t=>t.queryName);
  });
  const notes=['Counts cover granted cells visible before and after the trial.'];
  if(linked)notes.push('Query and linked file results are snapshots. Use Data → Refresh All separately.');
  return notes;
}
function agentProposal(trial){
  const scalar=({type,value})=>({type,value});
  return {
    format:agentPlanType,workbook:book.name,
    edits:trial.edits.map(({address,before,value,calendar})=>({address,from:before,to:value,...(calendar?{calendar}:{})})),
    watch:trial.outputs.map(({address,before,after})=>({address,from:scalar(before),to:scalar(after)}))
  };
}
function agentSummary(scope,trial){
  const changes=agentDiff(scope,trial.test),plan=agentProposal(trial);
  return {inputs:plan.edits,outputs:trial.outputs,...changes,notes:agentWarnings(scope),
    proposal:trial.edits.some(e=>e.before!==e.value)?plan:null};
}
function agentPreview(scope,{edits,watch}){
  return agentSummary(scope,agentTrial(scope,edits,agentWatch(scope,watch)));
}
// Rank raw Blood values, never display strings. A locale's date spelling
// and currency rounding must not change the winning inputs. Keep ties.
function agentRankComparisons(points,rows){
  const ranges=[];
  for(const [n,p] of points.entries()){
    const valid=rows.filter(row=>row.outputs?.[n]?.type==='number');
    if(!valid.length)continue;
    const tag=transformCell(book,model,p.i,p.x,p.y)[0];
    const measure=tag==='d'?'date':tag==='t'?'time':'number';
    const ordered=valid.slice().sort((a,b)=>a.outputs[n].value-b.outputs[n].value);
    function edge(row){
      const result=row.outputs[n];
      const inputs=valid.filter(r=>r.outputs[n].value===result.value).map(r=>r.value);
      return {result,inputs:[...new Set(inputs)]};
    }
    ranges.push({address:p.address,measure,compared:valid.length,skipped:rows.length-valid.length,
      minimum:edge(ordered[0]),maximum:edge(ordered.at(-1))});
  }
  return ranges;
}
function agentSweep(scope,{input,values,watch}){
  agentCheckCalc();
  const points=agentWatch(scope,watch),start=agentInput(scope,input,values[0]);
  const rows=values.map(value=>{
    try{
      const trial=agentTrial(scope,[{address:input,value}],points);
      return {value,outputs:trial.outputs.map(v=>v.after),...agentDiff(scope,trial.test,0)};
    }catch(e){
      if(e instanceof WorkbookToolError)return {value,issue:e.message};
      throw e;
    }
  });
  return {input:start.address,current:start.before,watch:points.map(p=>p.address),rows,
    comparisons:agentRankComparisons(points,rows),notes:agentWarnings(scope)};
}
function agentGoalTrial(scope,{input,output,goal,watch=[]}){
  agentCheckCalc();
  const start=agentInput(scope,input,0),target=scope.point(output);
  // The target is always the first watched output, even when an assistant
  // explicitly asks to watch it under an alternative spelling.
  const points=[target,...agentWatch(scope,watch).filter(p=>p.id!==target.id)];
  agentRequire(model.getCellContent(target.i,target.y+1,target.x+1).startsWith('=')&&agentValue(target).type==='number',
    'The target must be a formula returning a number.');
  let value;
  try{value=+model.seek(target.id,start.id,goal,model.lastCalculation).point}
  catch{throw new WorkbookToolError('Blood could not find a solution for that target.')}
  const trial=agentTrial(scope,[{address:input,value}],points),actual=trial.outputs[0].after;
  agentRequire(actual.type==='number'&&Math.abs(actual.value-goal)<=1e-10*Math.max(1,Math.abs(goal)),
    'The proposed solution did not reach the target on recalculation.');
  return trial;
}
function agentGoalSeek(scope,args){
  return {goal:args.goal,...agentSummary(scope,agentGoalTrial(scope,args))};
}
