'use strict';
// This preview is deliberately separate from investigate. Neither a
// diagnostic tool nor a saved observation can provide candidate values or
// authorize trials. Require a second request and an independent checkpoint.
const recoveryTools=['preview_recovery','trace_issues','check_cells','preview_inputs'];
function recoveryCheckpoints(scope,items){
  const points=agentWatch(scope,items.map(item=>item.address));
  const checks=points.map(({address},j)=>({...items[j],address}));
  for(const point of points){
    const cell=changeCell(scope,point,'Choose ordinary visible formulas for the expected results.');
    const v=agentValue(point);
    agentRequire(cell.formula&&(v.type==='error'&&visibleErrorCodes.has(v.value)||cell.serial!=null&&Number.isFinite(+cell.serial)),
      'Use visible numeric or error formulas as checkpoints.');
  }
  return {points,checks};
}
function* recoverySteps(scope,args,allowed){
  agentRequire(scope.formulas&&recoveryTools.every(name=>allowed.has(name)),
    'Grant formula access, trace_issues, check_cells and preview_inputs before testing candidates.');
  agentCheckCalc();
  const {values,basis='errors'}=args,saved=basis==='saved';
  agentRequire(new Set(values).size===values.length,'Each candidate must be a different number.');
  const initialArgs={basis,includeInputs:true,limit:1},memo={};
  validateToolInput(allowed,'trace_issues',initialArgs);
  const input=scope.point(args.input),{address}=input;
  changeCell(scope,input);
  const {before:current,calendar}=agentInput(scope,address,0,args.calendar);
  const meta=calendar?{calendar}:{};
  const {points,checks}=recoveryCheckpoints(scope,args.checks);
  const watch=checks.map(check=>check.address);
  validateToolInput(allowed,'check_cells',{checks});
  yield {phase:'Checking the shared input and visible errors…'};
  const initial=yield* issueTraceSteps(scope,initialArgs,memo);
  agentRequire(!initial.partial,'A complete trace is required. Check visibility and the granted sheets.');
  const before=agentCheckCells(scope,{checks});
  agentRequire(before.items.some((it,i)=>!it.passed&&memo.positions.has(points[i].id)),
    saved?'Include a failed checkpoint at a difference from the original Excel results.':
      'Include an affected formula showing an error.');
  const shared=initial.inputs.find(v=>v.address===address);
  agentRequire(shared,'Choose a shared numeric input reported by the current trace.');
  const zero={basis:'errors',requireClean:true};
  validateToolInput(allowed,'trace_issues',zero);
  const basisChecks=[zero];
  let initialErrors=initial.issues,savedCount=0;
  if(saved){
    // Do not trade a matching saved result for a newly failing result.
    // Treat Excel's saved answers as additional constraints only. They
    // never supply the list of rates or the operator's expected amount.
    const original={basis:'saved',requireClean:true};
    validateToolInput(allowed,'trace_issues',original);basisChecks.push(original);
    const errors=yield* issueScan(scope,zero);
    initialErrors=errors.rows.length;
    savedCount=initial.checked;
  }
  const job={format:'khartoum.recipe/v1',steps:[...basisChecks.map(args=>({tool:'trace_issues',args})),
    {tool:'check_cells',args:{checks}}]};
  const expected=checks.map(c=>'n'+c.expected),tolerance=checks.map(c=>'n'+(c.tolerance??0));
  // A generator may yield to the UI. Never leave a temporary calculation
  // attached to the worksheet between two synchronous iterator calls.
  function* inspect(calc,scan){
    for(;;){
      const step=withAgentWorkbook(book,calc,()=>scan.next());
      if(step.done)return step.value;
      yield step.value;
    }
  }
  // Discard each temporary calculation as soon as its typed evidence
  // is recorded. Keep at most one proposal per candidate, never its model.
  const trials=[],evidence=[];
  function* test(value,phase){
    const edits=[{address,value,...meta}];
    validateToolInput(allowed,'preview_inputs',{edits,watch});
    const trial=yield* agentTrialSteps(scope,edits,points,phase);
    const calc=trial.test;
    agentRequire(sameAgentRows(scope,calc),'A trial changed the set of visible rows.');
    const actual=withAgentWorkbook(book,calc,()=>{
      const proposed=changeCell(scope,input);
      const kind=calendar?(calendar.resultType==='date'?'d':'t'):'n';
      agentRequire(proposed.raw[0]===kind&&+proposed.serial===value,'The input changed precision or type.');
      return points.map(point=>{
        const v=changeCell(scope,point);
        return v.serial!=null&&Number.isFinite(+v.serial)?'n'+v.serial:'?';
      });
    });
    const {changed,clearedErrors:cleared,newErrors:introduced}=agentDiff(scope,calc,0);
    const check=agentCheckCells({...scope,calc},{checks});
    let different=0;
    if(saved){
      const after=yield* inspect(calc,issueScan(scope,basisChecks[1]));
      agentRequire(after.checked===savedCount,'The proposed copy changed the set of saved results.');
      different=after.rows.length;
    }
    return {proposal:agentProposal(trial),actual,cleared,introduced,different,changed,passed:check.passed,calc};
  }
  for(const [i,value] of values.entries()){
    try{
      const {proposal,actual,cleared,introduced,different,changed,passed}=yield* test(value,'Testing candidate '+(i+1)+' of '+values.length+'…');
      evidence.push({cleared,introduced,actual,different});
      trials.push({proposal,changed,passed});
    }catch(error){
      if(!(error instanceof WorkbookToolError))throw error;
      evidence.push({unavailable:true});trials.push(null);
    }
  }
  const {status,matches,passed,remaining}=agentTableCalculate(engine.check_recovery,{initial:initialErrors,saved:savedCount,expected,tolerance,trials:evidence});
  const rows=values.map((value,i)=>{
    if(!trials[i])return {value,status:'unavailable'};
    agentRequire(passed[i]===trials[i].passed,'Checkpoint values did not agree on this copy.');
    return {value,status:remaining[i]?'errors':passed[i]!==checks.length?'mismatch':evidence[i].different?'different':'match',
      ...(saved?{different:evidence[i].different}:{}),
      remaining:remaining[i],introduced:evidence[i].introduced,passed:passed[i],
      ...(args.includeResults?{results:evidence[i].actual.map(v=>v==='?'?null:+v.slice(1))}:{})};
  });
  const search={status,basis,input:address,starts:shared.starts,...(shared.reads?{reads:shared.reads}:{}),...meta,
    initial:initialErrors,goals:checks.length,
    ...(saved?{saved:savedCount,different:initial.issues}:{}),
    candidates:values.length,matches:matches.length,rows};
  if(status!=='proposed')return {search,inputs:[],outputs:[],changed:0,clearedErrors:0,newErrors:0,proposal:null,checks:null};
  // A second, independent calculation of the sole candidate must reproduce
  // the exact proposal and satisfy the same two checks used during review.
  const j=matches[0],candidate=trials[j];
  const proof=yield* test(values[j],'Rechecking the only matching input…');
  agentRequire(current!==values[j]&&sameAgentData(candidate.proposal,proof.proposal)&&
    proof.changed===candidate.changed&&proof.cleared===initialErrors&&!proof.introduced&&!proof.different&&proof.passed===checks.length,
    'The result changed on replay. No proposal is available.');
  for(const args of basisChecks){
    const verified=yield* inspect(proof.calc,issueTraceSteps({...scope,calc:proof.calc},args));
    agentRequire(verified.ok&&!verified.partial,'The proposed copy has remaining issues or an incomplete trace.');
  }
  const {proposal}=proof;
  return {search,inputs:proposal.edits,outputs:proposal.watch.map(({address,from:before,to:after})=>({address,before,after})),
    changed:proof.changed,newErrors:0,clearedErrors:proof.cleared,proposal,checks:job};
}
function agentRecovery(scope,args,allowed){
  return finishWorkbookSteps(recoverySteps(scope,args,allowed),step=>step.trial?agentCalculateStep(step):undefined);
}
