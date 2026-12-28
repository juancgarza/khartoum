'use strict';
// Shared simulation for the offline worksheet and the read-only reader.
// Never trust a proposed formula. Recreate it from accessible neighbors.
function sameAgentData(a,b){
  if(a===b)return true;
  if(!a||!b||typeof a!=='object'||typeof b!=='object'||Array.isArray(a)!==Array.isArray(b))return false;
  const keys=Object.keys(a);
  return keys.length===Object.keys(b).length&&keys.every(k=>Object.hasOwn(b,k)&&sameAgentData(a[k],b[k]));
}
function agentPlanTrial(scope,plan){
  if(plan?.format===recordPlanType){
    agentRequire(plan.workbook===book.name,'This proposal belongs to a different workbook.');
    agentRequire(agentCheck(agentContracts.preview_record.inputSchema,plan.request),'Check the record, input and watched fields.');
    const trial=agentRecordTrial(scope,plan.request),expected=agentRecordPlan(trial);
    agentRequire(sameAgentData(plan,expected),'The record moved or changed. Preview the record again.');
    agentRequire(trial.edits.some(e=>e.before!==e.value),'This record already has the proposed value.');
    return {plan:expected,repairs:false,trial};
  }
  if(plan?.format===columnPlanType){
    agentRequire(plan.workbook===book.name,'This proposal belongs to a different workbook.');
    agentRequire(Array.isArray(plan.watch)&&plan.request&&typeof plan.request==='object'&&
      !Array.isArray(plan.request)&&!Object.hasOwn(plan.request,'watch'),'Choose a valid column plan.');
    const args={...plan.request,...(plan.watch.length?{watch:plan.watch.map(w=>w?.address)}:{})};
    agentRequire(agentCheck(agentContracts.preview_column.inputSchema,args),'Check the column fields, operation and optional number.');
    const trial=agentColumnTrial(scope,args),expected=agentColumnPlan(trial);
    agentRequire(sameAgentData(plan,expected),
      'The proposed column no longer matches the table, formula or results. Preview the calculation again.');
    return {plan:expected,trial,column:true,repairs:false};
  }
  const repairs=plan?.format===repairPlanType;
  agentRequire((repairs||plan?.format===agentPlanType)&&Array.isArray(plan.edits)&&Array.isArray(plan.watch),
    'Use a khartoum.proposal/v1, khartoum.record/v1, khartoum.formula-repairs/v1 or khartoum.calculated-column/v1 proposal from the agent.');
  agentRequire(plan.workbook===book.name,'This proposal belongs to a different workbook. Open the named workbook first.');
  const watch=plan.watch.map(w=>w?.address);
  let trial,expected;
  if(repairs){
    // Discard all proposed expressions before the trial. Only the geometry
    // can ask for a scan. The live neighbors must recreate every expression.
    const args={range:plan.range,axis:plan.axis,addresses:plan.edits.map(e=>e?.address),...(watch.length?{watch}:{})};
    agentRequire(agentCheck(agentContracts.preview_repairs.inputSchema,args),'Check the scan, selected cells and watched results.');
    trial=agentRepairTrial(scope,args);expected=agentRepairPlan(trial);
  }else{
    const args={edits:plan.edits.map(e=>({address:e?.address,value:e?.to,...(e?.calendar?{calendar:e.calendar}:{})})),watch};
    agentRequire(agentCheck(agentContracts.preview_inputs.inputSchema,args),'Check the addresses, input values and watched cells.');
    trial=agentTrial(scope,args.edits,agentWatch(scope,watch));expected=agentProposal(trial);
  }
  agentRequire(sameAgentData(plan,expected),
    'The proposal no longer matches the inputs or calculated results. Generate a fresh preview.');
  agentRequire(trial.edits.some(e=>e.before!==e.value),'These inputs already have the proposed values.');
  return {plan:expected,repairs,trial};
}

function sameAgentRows(scope,trial){
  return scope.tabs().every(i=>{
    const a=model.filteredRows[i],b=trial.filteredRows[i];
    return a.size===b.size&&[...a].every(row=>b.has(row));
  });
}
// Only the operator can supply both documents. Never offer this as a tool.
// Each pass reads a separate calculation through the same grant and the
// same handler as a normal recipe. Leave the live workbook and model alone.
function agentPlanChecks(scope,plan,steps,receipt,invoke){
  const {repairs,column,trial}=agentPlanTrial(scope,plan);
  agentRequire(sameAgentRows(scope,trial.test),
    'The proposal changes which rows are visible. Remove the filters before comparing checks.');
  function evaluate(calc,pendingColumn){
    // Checks never expose expression text. Only a comparison explicitly
    // granted formula access may inspect the relative patterns internally.
    const reader={...scope,calc,formulas:false,pendingColumn};
    return receipt(steps.map(({tool,args})=>({tool,result:invoke(tool,args,reader)})));
  }
  const before=evaluate(model,column?trial.request:null);
  // Table checks and structural references need the projected table
  // metadata as well as the recalculated cells.
  const after=column?withAgentWorkbook(trial.copy,trial.test,()=>evaluate(trial.test)):evaluate(trial.test);
  const {changed,newErrors,clearedErrors}=agentDiff(scope,trial.test,0);
  return {kind:column?'column':repairs?'formulas':'inputs',edits:column?trial.count:trial.edits.filter(e=>e.before!==e.value).length,
    changed,newErrors,clearedErrors,before,after};
}
function agentCheckStep(tool,args){
  return ['check_cells','check_record','check_table','check_rounding','check_refresh','check_links','reconcile_tables','compare_records','compare_range','audit_formulas'].includes(tool)||
    tool==='check_excel'&&args?.requireMatch===true||tool==='trace_issues'&&args?.requireClean===true;
}
function sameAgentResults(left,right){
  if(left.results.length!==right.results.length)return false;
  for(const [i,{cells}] of left.results.entries()){
    const other=right.results[i].cells;
    if(cells.size!==other.size||left.filteredRows[i].size!==right.filteredRows[i].size)return false;
    for(const row of left.filteredRows[i])if(!right.filteredRows[i].has(row))return false;
    for(const [key,v] of cells){
      const next=other.get(key);
      if(!next||v.type!==next.type||v.text!==next.text||!sameAgentData(v.array,next.array)||
        !sameAgentData(v.blocked,next.blocked))return false;
    }
  }
  return true;
}
