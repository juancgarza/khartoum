'use strict';
// Shared by the offline worksheet and the CLI. Each open() call gets the
// same immutable workbook bytes, grant and clock, with private Blood memory.
// Neither recipes nor tool clients get the capability to open a workbook.
const agentBatch=(()=>{
  // A run can pin one real UTC instant. Recipes and tool requests
  // cannot change the clock. Only the operator can choose it.
  function clock(text){
    if(typeof text!=='string'||!/^\d{4}-\d\d-\d\d(?:T\d\d:\d\d:\d\d(?:\.\d{3})?Z)?$/.test(text)||text.slice(0,4)<'1900')return null;
    const canonical=text.length===10?text+'T00:00:00.000Z':text.length===20?text.slice(0,-1)+'.000Z':text;
    const instant=new Date(canonical);
    if(!Number.isFinite(+instant)||instant.toISOString()!==canonical)return null;
    // The fictitious leap day in the 1900 system is not a UTC date.
    const days=instant.getTime()/86400000+25569;
    return {now:days<61?days-1:days,asOf:canonical.replace('.000Z','Z')};
  }
  const isCheck=(tool,args)=>['check_cells','check_record','check_table','check_rounding','check_refresh','check_links','reconcile_tables','compare_records','compare_range','audit_formulas'].includes(tool)||tool==='check_excel'&&args?.requireMatch===true||tool==='trace_issues'&&args?.requireClean===true;
  function replay(session,job,mark=()=>{}){
    const steps=session.recipes.validate(job);
    return session.recipes.receipt(steps.map(({tool,args},i)=>{
      mark(i+1);
      return {tool,result:session.call(tool,args)};
    }));
  }
  function verify(first,second){
    const count=first.steps.length;
    // Both receipts come from the same tool implementations with the same
    // ordered arguments. Compare every returned field, not just the verdict.
    for(let i=0;i<Math.max(count,second.steps.length);i++){
      if(JSON.stringify(first.steps[i])!==JSON.stringify(second.steps[i]))
        return {identical:false,step:i+1,replays:1};
    }
    const identical=JSON.stringify(first.checks)===JSON.stringify(second.checks);
    return {identical,steps:count,replays:1};
  }
  function summarize({tool,result},locations){
    if(tool==='investigate'){
      const {status,steps,budget,lead,trail}=result;
      const investigation={status,steps,budget,lead,skipped:trail.filter(s=>s.status!=='read').length};
      const step={tool,status:'observed',investigation};
      const first=trail.find(s=>s.result?.issues);
      if(locations&&first)Object.assign(step,{issues:first.result.sample.map(({address,kind})=>({address,kind})),
        exceptions:first.result.groups});
      return step;
    }
    if(tool==='inspect_spill'){
      const {state,rows,columns,total}=result;
      const step={tool,status:'observed',spill:{state,rows,columns,total}};
      if(locations&&total)Object.assign(step,{issues:result.items.map(({address,kind})=>({address,kind})),exceptions:total});
      return step;
    }
    if(tool==='trace_issues'){
      const {basis,checked,issues,starts,groups,cycles,shared,partial,ok,failed}=result;
      const trace={basis,checked,issues,starts,groups,cycles,shared,partial};
      const step=isCheck(tool,result)?{tool,status:ok?'passed':'review',checked,failed,trace}:{tool,status:'observed',trace};
      if(locations&&issues)Object.assign(step,{issues:result.items.map(({address,kind})=>({address,kind})),exceptions:result.total});
      return step;
    }
    if(tool==='check_excel'){
      const {checked,matched,held,unavailable,dateOrder,calendar,dateReview,ok,failed}=result;
      const excel={checked,matched,held,unavailable,dateOrder,calendar};
      if(dateReview)Object.assign(excel,{reason:dateReview.reason,suggestion:dateReview.suggestion});
      const step=isCheck(tool,result)?{tool,status:ok?'passed':'review',checked,failed,excel}:{tool,status:'observed',excel};
      if(locations&&matched<checked)Object.assign(step,{issues:result.differences,exceptions:checked-matched});
      return step;
    }
    if(tool==='explain_change'){
      const {inputs,combinations,orders,verified,basis,savedResults}=result;
      return {tool,status:'observed',inputs,combinations,orders,verified,basis,savedResults};
    }
    if(!isCheck(tool))return {tool,status:'observed'};
    const {checked,failed,ok}=result;
    const step={tool,status:ok?'passed':'review',checked,failed};
    if(tool==='check_record')Object.assign(step,{record:result.status,matches:result.matches});
    if(tool==='compare_range'){
      const {inputs,formulas,results,changed,changedValues,newErrors,clearedErrors,numeric,rule}=result;
      step.rangeChanges={inputs,formulas,results,changed,changedValues,newErrors,clearedErrors,numeric,rule};
    }
    if(tool==='compare_records')Object.assign(step,{versions:result.counts,moved:result.moved,cells:result.cells,formulas:result.formulas,
      valueChanges:result.valueChanges,formulaChanges:result.formulaChanges});
    if(tool==='reconcile_tables')Object.assign(step,{repeated:result.repeated,groups:result.statusCounts});
    if(tool==='check_table'||tool==='reconcile_tables')Object.assign(step,{rows:result.rows,affected:result.affected,omittedRows:result.omittedRows});
    if(tool==='check_table'&&result.missing)step.missing=result.missing;
    if(tool==='check_rounding')Object.assign(step,{rows:result.rows,numbers:result.numbers,rounded:result.changed,
      suppressed:result.hidden+Number(!!result.hiddenTarget),invalid:result.invalid+result.errors+Number(!!result.badTarget),
      matches:result.matches,drift:result.drift,...(result.missing?{missing:1}:{})});
    if(tool==='check_links')Object.assign(step,{linked:result.total,files:result.files});
    if(tool==='check_refresh')Object.assign(step,{rows:result.rows,refreshedRows:result.refreshedRows,affected:result.affected,errors:result.errors});
    if(tool==='audit_formulas')Object.assign(step,{examined:result.examined,skipped:result.skipped});
    if(locations&&!ok){
      const items=tool==='check_cells'||tool==='check_record'||tool==='compare_range'?result.items.filter(item=>item.address&&!item.passed):
        tool==='compare_records'?result.items.filter(item=>item.status!=='same'):
        tool==='reconcile_tables'?result.items.filter(item=>item.status!=='matched'):result.items;
      step.issues=items.map(row=>({address:row.address,...(tool==='check_table'?{rule:row.rule}:{}),
        ...(tool==='audit_formulas'||tool==='check_refresh'||tool==='check_links'||tool==='check_rounding'||tool==='compare_range'?{kind:row.kind}:tool==='compare_records'?{kind:row.status,side:row.side,group:row.group}:tool==='reconcile_tables'?{kind:row.status,group:row.group}:{})}));
      step.exceptions=tool==='check_cells'||tool==='check_record'||tool==='reconcile_tables'||tool==='compare_records'||tool==='compare_range'?failed:result.total;
      if(tool==='audit_formulas'&&!step.exceptions)step.noPattern=true;
    }
    return step;
  }
  // Strip arguments, actual values and formula source from an operator's
  // comparison. An assertion's position is stable for cell and table rules.
  // Reconciliation groups can split or merge, so compare their totals only.
  function proposal({kind,edits,changed,newErrors,clearedErrors,before,after},locations=false){
    const steps=before.steps.map((entry,i)=>{
      const first=summarize(entry,locations),last=summarize(after.steps[i],locations);
      const {tool,...left}=first,{tool:_,...right}=last;
      const step={tool,before:left,after:right};
      const list=tool==='check_table'?'rules':tool==='check_cells'||tool==='check_record'?'items':null;
      if(list){
        const fixed=[],regressed=[];
        const next=after.steps[i].result[list];
        entry.result[list].forEach(({passed},j)=>{
          if(passed!==next[j].passed)(passed?regressed:fixed).push(j+1);
        });
        Object.assign(step,{fixed,regressed});
      }
      return step;
    });
    return {format:'khartoum.review/v1',kind,edits,changed,newErrors,clearedErrors,
      before:before.checks,after:after.checks,steps};
  }
  const error=(index,reason,step)=>({index,status:'error',reason,...(step?{step}:{})});
  function run(open,job,{index,verify:repeat=false,locations=false}){
    let phase='workbook',step=0,verification;
    function read(){
      step=0;
      const session=open();
      phase='recipe';
      return replay(session,job,i=>{phase='step';step=i});
    }
    try{
      const receipt=read();
      if(repeat){
        phase='reopen';
        verification=verify(receipt,read());
        if(!verification.identical)return error(index,'changed',verification.step);
      }
      const {checks}=receipt;
      return {index,status:checks?(checks.ok?'passed':'review'):'observed',
        ...(checks?{checks}:{}),...(verification?{verification}:{}),
        steps:receipt.steps.map(step=>summarize(step,locations))};
    }catch{return error(index,phase,step)}
  }
  function report(files,asOf){
    const totals={files:files.length,passed:0,review:0,observed:0,errors:0,verified:0,checked:0,failed:0};
    for(const item of files){
      totals[item.status==='error'?'errors':item.status]++;
      if(item.verification?.identical)totals.verified++;
      if(item.checks){totals.checked+=item.checks.checked;totals.failed+=item.checks.failed}
    }
    return {format:'khartoum.batch/v1',...(asOf?{asOf}:{}),totals,files};
  }
  return Object.freeze({clock,isCheck,replay,verify,proposal,run,error,report});
})();
if(typeof module==='object'&&module.exports)module.exports=agentBatch;
