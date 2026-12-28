'use strict';
// Recipes contain projections, never a reference path or file handle. An
// operator picks a fresh baseline in the dialog for this run.
function agentNeedsBaseline(steps){
  return steps.some(s=>agentVersionTools.includes(s.tool)||s.tool==='compare_records'&&s.args.attached);
}
function agentComparesFormulas(steps){
  return steps.some(s=>s.tool==='trace_issues'||s.tool==='investigate'||s.tool==='inspect_spill'||agentVersionTools.includes(s.tool)||s.tool==='compare_records'&&s.args.formulas);
}
function takeEarlierWorkbook(draft,state){
  if(!draft.changeEarlier)return;
  const {workbook,label,file}=draft.changeEarlier;
  state.baselineFile=file||changeBaselineFile(workbook,label||'Earlier');
  delete draft.changeEarlier;
}
function agentBaselinePicker(state,message,changed=()=>{}){
  const picker=element('input');picker.type='file';picker.accept='.xlsx,.khartoum';picker.hidden=true;
  picker.setAttribute('aria-label','Baseline workbook');
  const choose=action('Choose baseline…',()=>picker.click(),'outline','FileUp');
  const name=element('span','aw-hint');name.setAttribute('role','status');
  const remove=action('Remove baseline',()=>set(null),'outline','X');
  const saved=action('Saved versions…',()=>pickSavedBaseline(saved,set),'outline','History');
  const row=group(picker,choose,saved,name,remove);row.classList.add('aw-baseline');
  function paint(){
    name.textContent=state.baselineFile?.name||'The comparison needs a local .xlsx or .khartoum file.';
    remove.hidden=!state.baselineFile;
  }
  function set(file){
    message.textContent='';
    state.baselineFile=null;
    if(file&&!agentFileSpec(file))message.textContent='Choose a nonempty .xlsx or .khartoum file up to 64 MiB.';
    else state.baselineFile=file;
    paint();changed();choose.focus();
  }
  picker.onchange=()=>{const file=picker.files[0];picker.value='';if(file)set(file)};
  paint();
  return row;
}
async function agentBaselineBytes(file){
  const info=file&&agentFileSpec(file);
  agentRequire(info,'Choose a baseline workbook for this comparison.');
  try{return {...info,source:new Uint8Array(await file.arrayBuffer())}}
  catch{throw new WorkbookToolError('The baseline file changed or could not be read. Select it again.')}
}
async function agentBaselineRead(file,task){
  return agentBaselineData(await agentBaselineBytes(file),task);
}
async function agentBaselineData({source,kind,name},task){
  try{
    const workbook=readWorkbookData(source,kind,name);
    if(!task)return revisionWorkbook(workbook);
    const {ticket,signal,guard}=task;
    const calc=await agentWorkerModel(ticket,workbook,signal,guard,null,'Earlier version');
    withAgentWorkbook(workbook,calc,()=>finishImportedRows(calc));
    return {workbook,calc};
  }catch(error){
    if(task)requireAgentRevision(task.ticket,task.signal,task.guard);
    throw new WorkbookToolError('Could not open the baseline workbook. Check it in Khartoum.');
  }
}
async function changeWorkerRead(args,reference,{ticket,signal,guard},progress,grant={tools:['explain_change'],formulas:true},replay,tool='explain_change'){
  requireAgentRevision(ticket,signal,guard);
  validateToolInput(agentToolAccess(grant,reference),tool,args);
  try{
    const pending=tool==='preview_restore'?restoreSteps(grant,args,reference):changeSteps(grant,args,reference);
    const steps=replay?{next:value=>withAgentWorkbook(replay.copy,replay.test,()=>pending.next(value))}:pending;
    const report=await runAgentSteps(steps,ticket,signal,guard,progress);
    requireAgentRevision(ticket,signal,guard);
    return toolReply(tool==='preview_restore'?report:changeReply(report,args));
  }catch(error){throw toolFailure(error)}
}
function agentGateSession(gate,formulas=false){
  return agentSession({formulas:!!(formulas||gate.formulas)},gate.reference);
}
function showRevisionStep(data,describe,table,jump){
  describe(data.passed+' of '+data.checked+' records match · '+data.moved+' moved · '+
    data.valueChanges+' changed values · '+(data.formulas?data.formulaChanges+' formula changes':'Values only'));
  if(data.items.length)table(['Change','Before','After','Changed fields'],data.items.map(row=>{
    const side=(which)=>{
      const set=row[which];
      if(!set.count)return '—';
      const link=which==='before'&&data.attached?element('span','',set.first):jump(set.first);
      return set.count===1?link:group(link,element('span','aw-hint','+'+(set.count-1)+' more'));
    };
    const fields=[...new Set([...row.values,...row.formulas])].map(j=>data.after.fields[j-1]+
      (row.formulas.includes(j)?' (formula)':''));
    return [revisionLabels[row.status],side('before'),side('after'),fields.join(', ')||'—'];
  }));
  if(data.next!=null)describe('More results start at offset '+data.next+'.');
}
