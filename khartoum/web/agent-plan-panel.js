'use strict';
// A proposal cannot choose its own acceptance test. The operator supplies
// a separate recipe or explicitly picks the draft in this workbench.
function agentPlanPanel({review,session,draft,host,update,message,evaluate=checkedAgentProposal}){
  const picker=element('input');
  picker.type='file';picker.accept='.json,application/json';picker.hidden=true;
  const choose=action('Check with recipe…',()=>picker.click(),'outline','FileUp');
  const current=action('Use current recipe',()=>load({format:session.recipes.format,steps:draft.steps}),'outline','ListRestart');
  const remove=action('Remove checks',()=>{
    delete review.requirement;message.textContent='';
    render();choose.focus();
  },'outline','X');
  let permission;
  const invalidate=()=>{
    const gate=review.requirement;
    if(!gate)return;
    delete gate.reference;delete gate.results;delete gate.run;gate.formulas=false;
    update();
  };
  const compare=action('Run checks',async()=>{
    const gate=review.requirement;
    if(!gate?.job)return;
    invalidate();message.textContent='';
    const turn=gate.run={},steps=gate.job.steps;
    const current=()=>host.isConnected&&gate===review.requirement&&gate.run===turn;
    let summary;
    try{
      if(agentComparesFormulas(steps)){
        agentRequire(permission?.el.checked,'Allow formula access before comparing formulas.');
        gate.formulas=true;
      }
      if(agentNeedsBaseline(steps)){
        const data=await agentBaselineRead(gate.baselineFile);
        if(!current())return;
        gate.reference=data;
      }
      if(!current())return;
      summary=evaluate(review);
    }catch(error){if(current())message.textContent=error.message}
    if(!current())return;
    render(summary);
    (host.querySelector('[role=status]')||compare).focus();
  },'primary','ListChecks');
  const canUseDraft=draft.steps?.length&&draft.steps.every(({tool,args})=>agentCheckStep(tool,args));
  async function load(job,file){
    const gate=review.requirement={};
    message.textContent='';render();
    try{
      if(file){
        agentRequire(file.size>0&&file.size<=65536,'Open a JSON recipe up to 64 KiB.');
        const text=await file.text();
        if(!host.isConnected||review.requirement!==gate)return;
        try{job=JSON.parse(text)}catch{throw new WorkbookToolError('Open a valid JSON recipe.')}
      }
      gate.job={format:session.recipes.format,steps:agentDraftSteps(session,job,true)};
      render();compare.focus({preventScroll:true});
    }catch(error){
      if(!host.isConnected||review.requirement!==gate)return;
      message.textContent=error.message;remove.focus();
    }
  }
  picker.onchange=()=>{
    const file=picker.files[0];picker.value='';
    if(file)load(null,file);
  };
  function render(summary){
    const gate=review.requirement,job=gate?.job;
    update();
    const row=group(element('span','aw-hint',gate?'All proposed checks must pass.':'Test these changes before applying.'),
      element('div','grow'),...(gate?[remove]:canUseDraft?[current]:[]),choose,picker);
    host.replaceChildren(row);
    if(!job)return;
    const saveChecks=action('Save checks',()=>download('Khartoum.khrecipe.json',JSON.stringify(job,null,2)+'\n','application/json'),'outline','FileDown');
    const rules=element('ol','aw-checks');
    rules.setAttribute('aria-label','Selected checks');
    for(const [i,step] of job.steps.entries()){
      const item=element('li'),label=element('div','aw-step-label');
      label.append(element('strong','',agentStepNames[step.tool]),element('code','',agentStepText(step)));
      item.append(element('span','aw-index',String(i+1)),label);rules.append(item);
    }
    if(!summary){
      host.append(rules);
      if(agentNeedsBaseline(job.steps))host.append(agentBaselinePicker(gate,message,()=>{if(permission)permission.el.checked=false;invalidate()}));
      if(agentComparesFormulas(job.steps)){
        permission=checkBox(job.steps.some(s=>s.tool==='trace_issues')?'Allow formula access for these checks':
          'Allow formula comparisons for these checks',gate.formulas===true);
        permission.el.onchange=invalidate;
        host.append(permission.row);
      }
      host.append(group(compare,saveChecks,element('small','aw-hint','Compare the open workbook with a recalculated copy.')));
      return;
    }
    if(gate.baselineFile)host.append(element('small','aw-hint','Baseline · '+gate.baselineFile.name));
    const {before,after,steps}=summary;
    const count=({checked,failed})=>auditNumber(checked-failed)+' of '+auditNumber(checked);
    const result=element('div','aw-verdict'+(after.ok?'':' aw-failed'),
      'Now '+count(before)+'  →  Proposed '+count(after)+' passed'+(after.ok?'':' · '+auditNumber(after.failed)+' to review'));
    result.tabIndex=-1;result.setAttribute('role','status');
    const evidence=step=>{
      const lines=element('div','aw-plan-trace');
      for(const [label,check] of [['Now',step.before],['Proposed',step.after]]){
        if(step.tool==='check_rounding'){
          const status=check.missing?'New field missing':check.invalid?'Missing or invalid amount':
            check.suppressed?'Value suppressed by formatting':check.drift?'Summation precision':roundingVerdicts[check.matches];
          lines.append(element('span','',label+' · '+status));
          continue;
        }
        if(check.missing)lines.append(element('span','',label+' · New field missing for '+check.missing+' rule'+(check.missing===1?'':'s')));
        if(check.record&&check.record!=='unique')lines.append(element('span','',label+' · '+(check.matches?check.matches+' matches':'Missing record')));
        else if(check.noPattern)lines.append(element('span','',label+' · No matching neighbors'));
        else if(check.failed>(check.missing||0)){
          const issues=check.issues||[],list=[...new Set(issues.map(row=>(row.side==='before'?'Before · ':'')+row.address))];
          const sample=list.length?list.slice(0,4).join(', '):'No exceptions on this page';
          const extra=list.length>4||check.exceptions>issues.length?' · '+auditNumber(check.exceptions)+' total':'';
          lines.append(element('span','',label+' · '+sample+extra));
        }
      }
      if(step.regressed?.length)lines.append(element('span','aw-error','New failures · '+step.regressed.join(', ')));
      const omitted=step.after.omittedRows||step.after.skipped;
      if(omitted)lines.append(element('span','','Omitted · '+auditNumber(omitted)));
      if(!lines.childNodes.length)lines.textContent='—';
      return lines;
    };
    const table=agentResultTable('Proposal checks',['Check','Now','Proposed','Evidence'],
      steps.map((step,i)=>[(i+1)+'  '+agentStepNames[step.tool]+
        (step.tool==='check_rounding'?' · '+(gate.job.steps[i].args.field||gate.job.steps[i].args.range):''),count(step.before),
        element('span',step.after.failed?'aw-error':'aw-ready',count(step.after)),evidence(step)]));
    const details=element('details','aw-more');
    details.append(element('summary','','Inspect selected rules'),rules);
    const save=action('Save comparison',()=>{
      const safe=agentBatch.proposal(gate.results);
      download('Khartoum.khreview.json',JSON.stringify(safe,null,2)+'\n','application/json');
    },'outline','FileDown');
    host.append(result,table,details,group(save,saveChecks,element('small','aw-hint','The summary omits cell addresses, values and formulas.')));
  }
  render();
}
