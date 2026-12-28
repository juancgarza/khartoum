'use strict';
// Blood selects one named observation at a time. Only this module constructs
// its arguments, from the original scope and earlier, checked observations.
// Replies contain typed counts, short paths and addresses. Never pass a
// free-form cell value, expression, document path or edit to the policy.
const investigationPermission='Investigation can trace visible errors, inspect a spill, check direct workbook links and compare saved Excel results. It can test date settings only when listed in the step.';
const investigationTools=['investigate','trace_issues','inspect_spill','check_excel','check_links'];
const investigationActions=Object.freeze({
  errors:'trace_issues',error_path:'trace_issues',spill:'inspect_spill',links:'check_links',
  excel:'check_excel',differences:'trace_issues',saved_path:'trace_issues',dates:'check_excel'
});
function investigationGrant(allowed){
  return {formulas:true,tools:investigationTools.filter(name=>allowed.has(name))};
}
function investigationTrace(r){
  const {issues,checked,partial,starts,groups,cycles,shared}=r;
  const sample=r.items.slice(0,4).map(row=>{
    const {address,kind,path,hops,clipped,group,loop,count,starts}=row;
    return {address,kind,...(group?{group}:{}),...(loop?{loop}:{}),...(count?{count,starts}:{}),
      ...(row.error?{error:row.error}:{}),path,hops,...(clipped?{clipped:true}:{})};
  });
  if(r.view==='paths')return {address:r.target.address,starts:r.total,paths:sample};
  return {issues,checked,partial,starts,groups,cycles,shared,sample,...(r.inputs?{inputs:r.inputs}:{})};
}

function* investigationSteps(scope,{address,sheet,budget=8,testDates=false},allowed){
  agentRequire(!model.pendingCalculation?.size,'Recalculate pending formulas before investigating.');
  agentRequire(scope.formulas&&allowed.has('trace_issues'),'Allow formula access and trace_issues to investigate.');
  const tabs=scope.tabs(sheet),target=address?scope.point(address):null;
  agentRequire(!target||tabs.includes(target.i),'Choose a result on the sheet being investigated.');
  const location=sheet?{sheet}:{};
  const trail=[],observations=[],paths={},memo={};
  const original=allowed.has('check_excel')?importBaselines.has(importChecks.get(book)):null;
  // Without the grant, record a skipped check whether or not saved values
  // exist. Even the availability of a comparison is private.
  const request={budget,saved:original!==false,test_dates:testDates,observations};
  let spill=null,incomplete=false;
  for(;;){
    const {action,reason,lead,stop}=agentTableCalculate(engine.investigate,request);
    if(stop){
      const status=stop==='complete'&&incomplete?'limited':stop;
      return {status,budget,steps:trail.length,lead,original,sheets:tabs.length,...location,
        ...(target?{address:target.address}:{}),trail,...(stop==='budget'?{next:action}:{}),
        note:'Visible cells only. Paths and shared inputs are leads. Samples can omit other issues. No cells changed.'};
    }
    const tool=investigationActions[action];
    agentRequire(trail.length<budget&&Object.hasOwn(investigationActions,action),'Investigation stopped at its limit.');
    const step={action,reason,tool},facts={action};
    trail.push(step);observations.push(facts);
    if(!allowed.has(tool)){
      facts.blocked=true;step.status='permission';
      if(action==='excel')step.reason='compare_original';
      continue;
    }
    yield {progress:{action,step:trail.length,budget}};
    try{
      if(tool==='trace_issues'){
        const saved=action==='differences'||action==='saved_path',basis=saved?'saved':'errors';
        const path=action.endsWith('_path');
        const args={...location,basis,limit:4,...(path?{address:paths[basis]}:{includeInputs:true})};
        validateToolInput(allowed,tool,args);
        const r=yield* issueTraceSteps(scope,args,memo);
        step.result=investigationTrace(r);
        facts.issues=path?r.total:r.issues;
        if(!path&&r.issues){
          const selected=target&&memo.positions.has(target.id);
          paths[basis]=selected?target.address:r.items[0].path.at(-1);
          step.result.focus=selected?'selected':'sample';
          facts.shared=!!r.inputs?.length;
          facts.looped=r.cycles>0;
        }
        if(r.partial)incomplete=true;
        const candidate=r.items.find(v=>v.kind==='#SPILL!'||v.error==='#SPILL!');
        if(candidate&&(!spill||path))spill=candidate.address;
        facts.spill=!!candidate;
        facts.calendar=r.items.some(v=>!!v.calendar);
      }else if(action==='spill'){
        const args={address:spill,limit:4};
        validateToolInput(allowed,tool,args);
        const {origin,state,range,columns,rows,total,items,overflowRows,overflowColumns,note}=agentSpill(scope,args);
        step.result={origin,state,...(range?{range}:{}),...(rows?{rows,columns}:{}),total,items,
          ...(state==='edge'?{overflowRows,overflowColumns,note}:{})};
        facts.confirmed=['blocked','edge','capacity'].includes(state);
        if(!facts.confirmed)incomplete=true;
      }else if(action==='links'){
        const args={...location,limit:4};
        validateToolInput(allowed,tool,args);
        const {files,total,items}=yield* linkInventorySteps(scope,args);
        step.result={files,total,items};facts.issues=total;
      }else if(action==='excel'){
        const args={...location,limit:4};
        validateToolInput(allowed,tool,args);
        const {checked,matched,unavailable,held}=yield* checkExcelSteps(scope,args);
        step.result={checked,matched,unavailable,held};facts.issues=checked-matched;
        if(held||unavailable)incomplete=true;
      }else if(action==='dates'){
        agentRequire(testDates,'Allow the calendar trials before comparing settings.');
        const args={...location,suggestDates:true,limit:4};
        validateToolInput(allowed,tool,args);
        const {dateReview:r}=yield* checkExcelSteps(scope,args);
        step.result={reason:r.reason,suggestion:r.suggestion,trials:r.alternatives.length+1};
        facts.confirmed=!!r.suggestion;
      }
      step.status='read';
    }catch(error){
      // A hidden spill or a scan over its size limit cannot become proof
      // that the workbook is clean. Suppress potentially private details.
      if(!(error instanceof WorkbookToolError))throw error;
      facts.blocked=true;step.status='unavailable';
    }
  }
}
function agentInvestigate(scope,args,allowed){
  return finishWorkbookSteps(investigationSteps(scope,args,allowed),step=>step.trial?agentCalculateStep(step):undefined);
}
