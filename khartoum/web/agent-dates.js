'use strict';
// Use the original, visible formula locations for every calculation. Saved
// values are comparison targets only. Never send them or formula text.
function* agentDateComparison(scope,{sheet,dateOrder,calendar,limit=12}){
  agentRequire(importBaselines.has(importChecks.get(book)),'Open the original Excel workbook with saved formula results.');
  const current=scope.calc||model;
  let calc=current;
  if(dateOrder||calendar){
    calc=trialModel([],current);
    calc.dateOrder=dateOrder||current.dateOrder;calc.calendarLanguage=calendar||current.calendarLanguage;
    yield {trial:calc,copy:book,now:current.lastCalculation,operation:'Date comparison'};
  }
  return agentSavedComparison(scope,calc,{sheet,limit});
}
function agentSavedComparison(scope,calc,{sheet,limit=12}={}){
  const baseline=importBaselines.get(importChecks.get(book));
  agentRequire(baseline,'Open the original Excel workbook with saved formula results.');
  const tabs=new Map(scope.tabs(sheet).map(i=>[book.sheets[i].name,i]));
  const current=scope.calc||model;
  let checked=0,matched=0,priorMatches=0,improved=0,regressed=0,unavailable=0,held=0,changed=0;
  const differences=[],gains=[],losses=[];
  for(const [name,key,type,saved] of baseline){
    const i=tabs.get(name),x=key%maxCols,y=Math.floor(key/maxCols);
    if(i==null||!scope.visible(i,x,y))continue;
    const formula=current.inputs[i].get(key)?.startsWith('=');
    if(!scope.visible(i,x,y,calc)){unavailable++;continue}
    if(current.pendingCalculation?.has(i*tabStride+key)){held++;continue}
    const v=calc.results[i].cells.get(key),prior=current.results[i].cells.get(key);
    const before=formula&&sameExcelResult(type,saved,prior),after=formula&&sameExcelResult(type,saved,v);
    checked++;if(before)priorMatches++;if(after)matched++;
    if(prior?!sameExcelResult(prior.type,prior.text,v):v)changed++;
    if(before&&!after){
      regressed++;
      if(losses.length<limit)losses.push({address:agentAddress(i,x,y),kind:resultChangeKind(type,saved,v)});
    }
    if(after&&!before){
      improved++;
      if(gains.length<limit)gains.push({address:agentAddress(i,x,y),kind:resultChangeKind(type,saved,prior)});
    }
    if(!after&&differences.length<limit)differences.push({address:agentAddress(i,x,y),kind:formula?resultChangeKind(type,saved,v):'Formula lost'});
  }
  return {checked,priorMatches,matched,improved,regressed,changed,held,unavailable,
    dateOrder:calc.dateOrder,calendar:calc.calendarLanguage,differences,gains,losses};
}

// The workbench yields between trials and can stop after any of them.
// The CLI and MCP consume the same trials synchronously on their copy.
function* agentDateTrials(scope,args){
  const current=yield* agentDateComparison(scope,args),trials=[];
  let control;
  const languages=[current.calendar,...agentCalendarLanguages.filter(v=>v!==current.calendar)];
  const orders=[current.dateOrder,current.dateOrder==='MDY'?'DMY':'MDY'];
  for(const calendar of languages)for(const dateOrder of orders){
    const row=yield* agentDateComparison(scope,{...args,calendar,dateOrder});
    if(!control)control=row;
    else trials.push(row);
    yield {progress:{done:trials.length+1,total:languages.length*orders.length}};
  }
  const edits=row=>Number(row.calendar!==current.calendar)+Number(row.dateOrder!==current.dateOrder);
  const gain=row=>row.improved-row.regressed;
  trials.sort((a,b)=>gain(b)-gain(a)||a.regressed-b.regressed||edits(a)-edits(b));
  const first=trials[0],peers=trials.filter(row=>gain(row)===gain(first)&&row.regressed===first.regressed);
  const tied=peers.filter(row=>edits(row)===edits(first));
  let reason='suggested';
  if(current.held)reason='pending';
  else if(!current.checked)reason='empty';
  else if([control,...trials].some(row=>row.checked!==current.checked||row.unavailable))reason='visibility';
  else if(control.changed||control.improved||control.regressed)reason='unstable';
  else if(gain(first)<=0)reason='no_gain';
  else if(first.regressed)reason='regression';
  else if(tied.length>1)reason='tie';
  const summary=({calendar,dateOrder,checked,matched,improved,regressed})=>
    ({calendar,dateOrder,checked,matched,improved,regressed});
  const best=summary(first);
  const dateReview={reason,suggestion:reason==='suggested'?best:null,alternatives:trials.map(summary),
    tiedAtBest:peers.length,bestGains:first.gains,bestLosses:first.losses};
  return {...current,dateReview};
}
function agentDateVerdict(result,requireMatch){
  if(!requireMatch)return result;
  agentRequire(result.checked>0,'No visible saved formula results to check.');
  agentRequire(!result.held,'Recalculate pending formulas before requiring saved results to match.');
  const failed=result.checked-result.matched;
  return {...result,requireMatch:true,passed:result.matched,failed,ok:failed===0};
}
function agentDateArguments({suggestDates,requireMatch,dateOrder,calendar}){
  agentRequire(!requireMatch||!dateOrder&&!calendar,'Check the current settings with requireMatch. Use suggestDates for a separate preview.');
  agentRequire(!suggestDates||!dateOrder&&!calendar,'Choose either suggestDates or a specific date order and calendar.');
}
function* checkExcelSteps(scope,args){
  agentDateArguments(args);
  const {suggestDates,requireMatch,...options}=args;
  const result=yield* (suggestDates?agentDateTrials(scope,options):agentDateComparison(scope,options));
  return agentDateVerdict(result,requireMatch);
}
function agentCheckExcel(scope,args){
  return finishWorkbookSteps(checkExcelSteps(scope,args),({trial,now})=>trial?.calculate(now));
}
