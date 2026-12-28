'use strict';
// An explanation is read-only. A user can pick a verified combination to
// send to the ordinary proposal review, with separate typed expectations.
function canReviewCombination(data,mask){
  return data.canRestore&&Number.isInteger(mask)&&mask>=0&&mask<data.combinations-1&&
    data.items.every((item,j)=>!changeDefinition(item)||!!(mask&(1<<j)));
}
function changeRestore(data,mask,search){
  agentRequire(canReviewCombination(data,mask),'Keep the current formula and review numeric or logical inputs only.');
  const edits=[],checks=[];
  for(const [j,item] of data.items.entries()){
    if(changeDefinition(item))continue;
    const keep=mask&(1<<j);
    if(!keep)edits.push({address:item.address,value:item.earlier});
    checks.push({address:item.address,expected:keep?item.current:item.earlier});
  }
  const expected=data.trials[mask].result;
  checks.push({address:data.address,expected});
  const watch=[data.address];
  if(search?.goalCell){
    watch.push(search.goalCell);
    checks.push({address:search.goalCell,expected:search.goal});
  }
  return {request:{edits,watch},expected,
    job:{format:'khartoum.recipe/v1',steps:[{tool:'check_cells',args:{checks}}]}};
}

// Parse an explicit local calendar target, never a locale-dependent string
// or a JavaScript instant. A date without a clock means the start of the day.
function changeCalendarGoal(data,value){
  const date=data.resultType==='date',system=data.dateSystem==='1904';
  const invalid=date?'Enter YYYY-MM-DD with optional HH:MM or HH:MM:SS. A date alone means midnight.':
    'Enter elapsed hours as H:MM or H:MM:SS.';
  let day=0;
  if(date){
    const parts=/^(\d{4}-\d\d-\d\d)(?:[T ](\d\d:.+))?$/.exec(value);
    day=parts&&+parts[1].slice(0,4)>=1900?excelDate(parts[1],system):NaN;
    agentRequire(Number.isInteger(day)&&day>=0&&day<2958466-excelOffset(system)&&
      (day>0||system),invalid);
    if(!parts[2])return day;
    value=parts[2];
  }
  const found=/^(-?)(\d{1,8}):([0-5]\d)(?::([0-5]\d(?:\.\d{1,3})?))?$/.exec(value);
  agentRequire(found&&(!date||!found[1]&&+found[2]<24),invalid);
  const seconds=+found[2]*3600+ +found[3]*60+ +(found[4]||0);
  return day+(found[1]?-seconds:seconds)/86400;
}

// Fix the criterion before ranking. A cheaper edit that also moves or
// hides the criterion cannot serve as evidence that the target was met.
function restoreCellGoal(scope,data,address){
  const point=scope.point(address);
  agentRequire(point.address!==data.address&&!data.items.some(item=>item.address===point.address),
    'Use a separate goal cell outside the selected result and its changed inputs.');
  const cell=changeReader(scope).read(point);
  const kind=data.resultType==='date'?'d':data.resultType==='time'?'t':'n';
  agentRequire(cell.raw[0]===kind&&cell.serial!=null&&Number.isFinite(+cell.serial),
    'Use a visible goal cell of the same type as the result.');
  if(kind==='d')agentRequire(+cell.serial>=0&&+cell.serial<2958466-excelOffset(),'Use a valid Excel date as the deadline.');
  return {address:point.address,value:+cell.serial};
}

// Work exclusively from a verified set of paired trials. The caller may
// choose cells, a target and an edit budget, never supply trial outcomes.
function restoreSearch(scope,data,{allow,goal,calendarGoal,goalCell,maxEdits=5,relation='equal',tolerance=0}){
  if(goalCell!==undefined){
    agentRequire(goal===undefined&&calendarGoal===undefined,'Use goalCell alone to take the target from another cell.');
    const fixed=restoreCellGoal(scope,data,goalCell);
    goalCell=fixed.address;goal=fixed.value;
  }
  if(calendarGoal!==undefined){
    agentRequire(data.resultType&&goal===undefined,'Use calendarGoal alone with a date or time result.');
    goal=changeCalendarGoal(data,calendarGoal);
  }
  goal??=data.earlier;
  const editable=data.items.filter(v=>!changeDefinition(v));
  agentRequire(!editable.length||data.canRestore,
    'Use comparisons with numeric or logical inputs in automatic calculation mode.');
  const ids=new Set(editable.map(v=>v.address));
  const chosen=allow?new Set(allow.map(addr=>scope.point(addr).address)):ids;
  agentRequire(!allow||chosen.size===allow.length&&[...chosen].every(addr=>ids.has(addr)),
    'Select only distinct changed numeric or logical inputs. Formulas stay current.');
  agentRequire(relation==='equal'||tolerance===0,'Use an absolute tolerance only for an exact target.');
  const allowed=data.items.reduce((mask,item,j)=>chosen.has(item.address)?mask|(1<<j):mask,0);
  const {considered,matches,low,high}=agentTableCalculate(engine.restore_choices,{
    inputs:data.items.length,allowed,max_edits:maxEdits,results:data.trials.map(t=>'n'+t.result),goal:'n'+goal,
    relation,tolerance:String(tolerance)
  });
  const search={address:data.address,goal,...(goalCell?{goalCell}:{}),relation,tolerance,maxEdits,allow:[...chosen],
    ...(data.resultType?{resultType:data.resultType,dateSystem:data.dateSystem,unit:data.unit}:{}),
    earlier:data.earlier,current:data.current,considered,qualifying:matches.length,
    minimum:data.trials[low].result,maximum:data.trials[high].result,savedResults:data.savedResults,
    ...(data.revisedFormula?{revisedFormula:data.revisedFormula}:{}),...(data.replacement?{replacement:data.replacement}:{}),skipped:0};
  return {matches,search};
}
function* restoreSteps(grant,args,reference){
  agentCheckCalc();
  const data=yield* changeSteps(grant,args,reference);
  return yield* verifiedRestoreSteps(agentScope(grant),data,args);
}
function* verifiedRestoreSteps(scope,data,args){
  const {matches,search}=restoreSearch(scope,data,args);
  const noChange=(status,result=null)=>({search:{...search,status,result},inputs:[],outputs:[],
    changed:0,newErrors:0,clearedErrors:0,proposal:null,checks:null});
  if(matches[0]===data.combinations-1)return noChange('met',data.current);
  for(const mask of matches){
    const {request,job,expected}=changeRestore(data,mask,search);
    const phase='Checking candidate '+(search.skipped+1)+' of '+matches.length+'…';
    let trial;
    try{
      trial=yield* agentTrialSteps(scope,request.edits,agentWatch(scope,request.watch),phase);
      if(search.goalCell){
        const after=withAgentWorkbook(book,trial.test,()=>restoreCellGoal(scope,data,search.goalCell));
        agentRequire(after.value===search.goal,'The proposed inputs would move the selected goal.');
      }
    }catch(error){
      if(!(error instanceof WorkbookToolError))throw error;
      search.skipped++;continue;
    }
    // Replay the actual text that the editor would enter. Percentage
    // inputs, filters or validation rules may disqualify a combination.
    const visible=job.steps[0].args.checks.every(({address})=>{
      const {i,x,y}=scope.point(address);
      return scope.visible(i,x,y,trial.test);
    });
    const effects=agentDiff(scope,trial.test,0);
    if(!visible||effects.newErrors||!sameAgentRows(scope,trial.test)||!agentCheckCells({...scope,calc:trial.test},job.steps[0].args).ok){
      search.skipped++;continue;
    }
    const proposal=agentProposal(trial);
    const outputs=proposal.watch.map(({address,from:before,to:after})=>({address,before,after}));
    return {search:{...search,status:'proposed',result:expected,choice:mask+1},inputs:proposal.edits,outputs,
      ...effects,proposal,checks:job,notes:agentWarnings(scope)};
  }
  return noChange(matches.length?'blocked':'unreachable');
}
