'use strict';
// Keep a review tied to one live calculation and one autosave revision.
// A copy is bound only while building a request or decoding its answer.
function agentRevision(){
  return {owner:book,baseline:model,revision:storageState.latest,now:model.lastCalculation};
}
function sameAgentRevision(access){
  return book===access.owner&&model===access.baseline&&storageState.latest===access.revision&&
    model.lastCalculation===access.now&&!refreshingQueries;
}
function requireAgentRevision(access,signal,guard){
  agentRequire(!signal.aborted,'Calculation stopped.');
  guard();
  agentRequire(sameAgentRevision(access),'The workbook changed. Start the review again.');
}
async function agentWorkerModel(access,copy,signal,guard,passes=null,operation='Saved source review',candidate=null,now=access.now){
  const check=()=>requireAgentRevision(access,signal,guard);
  const local=read=>withAgentWorkbook(copy,access.baseline,read);
  check();
  const trial=candidate||local(configuredModel),steps=trial.calculationSteps(now);
  let output;
  for(;;){
    await new Promise(done=>setTimeout(done,0));
    check();
    const step=local(()=>steps.next(output));
    if(step.done)return trial;
    output=await calculateInWorker(step.value,now,signal,operation);
    check();
    if(passes)passes.push({source:step.value,now,output});
  }
}
// Large scans and rewrites yield at safe points. Each calculation runs
// in an isolated worker, including any second pass after applying filters.
async function runAgentSteps(steps,access,signal,guard,progress){
  let trial,deadline=performance.now()+24;
  for(;;){
    const step=steps.next(trial);
    if(step.done)return step.value;
    trial=undefined;
    if(!step.value&&performance.now()<deadline)continue;
    const {copy,phase,operation,trial:candidate,now,progress:status}=step.value||{};
    if(phase||status)progress?.(phase||status);
    await new Promise(done=>setTimeout(done,0));
    requireAgentRevision(access,signal,guard);
    if(copy){
      agentRequire(now===access.now,'The calculation time changed. Start the review again.');
      trial=await agentWorkerModel(access,copy,signal,guard,null,operation,candidate);
    }
    deadline=performance.now()+24;
  }
}
// Only the worksheet drives these calls asynchronously. Use the same
// permissions, schema, redaction and output limit as the offline reader.
async function workerToolRead(tool,args,grant,ticket,signal,guard,progress,replay){
  requireAgentRevision(ticket,signal,guard);
  validateToolInput(agentToolAccess(grant),tool,args);
  const bind=fn=>replay?withAgentWorkbook(replay.copy,replay.test,fn):fn();
  try{
    const scope=bind(()=>agentScope(grant));
    const pending=tool==='preview_links'?savedLinkSteps(scope,args):
      tool==='preview_recovery'?recoverySteps(scope,args,agentToolAccess(grant)):
      tool==='investigate'?investigationSteps(scope,args,agentToolAccess(grant)):
      tool==='trace_issues'?issueTraceSteps(scope,args):
      tool==='check_links'?linkInventorySteps(scope,args):checkExcelSteps(scope,args);
    const steps={next:input=>bind(()=>pending.next(input))};
    const result=await runAgentSteps(steps,ticket,signal,guard,progress);
    requireAgentRevision(ticket,signal,guard);
    return toolReply(tool==='preview_links'?result.report:result);
  }catch(error){throw toolFailure(error)}
}
