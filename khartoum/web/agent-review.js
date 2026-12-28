'use strict';
// Human-only transaction boundary. This file is never included in the
// command-line reader. A proposal is data, not a serialized operation.
function readAgentPlan(text){
  agentRequire(new TextEncoder().encode(text).length<=65536,'The proposal must fit within 64 KiB.');
  try{return JSON.parse(text)}
  catch{throw new WorkbookToolError('Paste the proposal object or open its JSON file.')}
}
function reviewAgentPlan(plan){
  agentRequire(!refreshingQueries,'Finish the current refresh before reviewing a proposal.');
  const scope=agentScope({formulas:plan?.format===repairPlanType||plan?.format===columnPlanType});
  const {trial,plan:expected,repairs,column}=agentPlanTrial(scope,plan);
  const inputs=column?[]:trial.edits.map(p=>({address:p.address,before:agentValue(p),after:agentValue(p,trial.test)}));
  const omit=column?(i,x,y)=>i===trial.i&&x===trial.x&&y>=trial.top-1&&y<=trial.bottom+Number(!!trial.expression.subtotal):null;
  return {owner:book,baseline:model,now:model.lastCalculation,plan:expected,inputs,repairs,column,
    outputs:trial.outputs,notes:agentWarnings(scope),trial,...agentDiff(scope,trial.test,64,omit)};
}
function checkedAgentProposal(review){
  const requirement=review.requirement;
  agentRequire(requirement?.job,'Choose a recipe of workbook checks.');
  agentRequire(book===review.owner&&model===review.baseline&&model.lastCalculation===review.now&&!refreshingQueries,
    'The workbook changed. Open a fresh proposal before checking it.');
  const session=agentGateSession(requirement,review.repairs||review.column);
  // A failed rerun must invalidate an earlier pass.
  delete requirement.results;
  const results=session.checkPlan(review.plan,requirement.job);
  requirement.results=results;
  return agentBatch.proposal(results,true);
}
function applyAgentPlan(review){
  const conflict='The workbook changed after review. Check a fresh preview before applying.';
  agentRequire(book===review.owner&&model===review.baseline&&model.lastCalculation===review.now,conflict);
  // Recheck grants, validation, inputs and outputs just before writing. A
  // live link or a changed rule can invalidate a still-open review window.
  const next=reviewAgentPlan(review.plan);
  agentRequire(sameAgentResults(review.trial.test,next.trial.test)&&sameAgentData(review.inputs,next.inputs)&&
    sameAgentData(review.outputs,next.outputs)&&sameAgentData(review.sample,next.sample),conflict);
  const gate=review.requirement;
  if(gate){
    agentRequire(gate.results?.after.checks.ok,'The proposed values must pass the selected checks.');
    const before=review.column?agentGateSession(gate,true).checkPlan(review.plan,gate.job).before:
      agentBatch.replay(agentGateSession(gate),gate.job);
    agentRequire(agentBatch.verify(gate.results.before,before).identical,conflict);
  }
  const edits=next.column?[]:next.trial.edits.filter(e=>e.before!==e.value);
  change(()=>{
    if(next.column){writeAgentColumn(next.trial);return}
    const previous=book.index;
    try{
      for(const e of edits){
        book.index=e.i;
        set(e.x,e.y,e.text);
      }
    }finally{book.index=previous}
  },false,null,()=>{
    agentRequire(sameAgentResults(next.trial.test,model),
      'The workbook recalculated differently. Khartoum rolled back the changes.');
    if(gate){
      // Verify actual recalculated cells and rule results inside the same
      // undo transaction, before rendering, saving or logging the change.
      const after=agentBatch.replay(agentGateSession(gate),gate.job);
      agentRequire(after.checks?.ok&&agentBatch.verify(gate.results.after,after).identical,
        'The applied checks differ from the preview. Khartoum rolled back the changes.');
    }
  },review.now);
  return next.column?1:edits.length;
}
