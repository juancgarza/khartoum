'use strict';
// Human-only path. No file or database adapter is available to this preview.
function writeRefreshResult(args,frame){
  const {s,t,range}=agentRefreshTarget(agentScope(),args);
  requireUnprotected(s);
  const data=transformResult(frame);
  const [l,top,r,d]=range;
  for(let y=top;y<=d;y++)for(let x=l;x<=r;x++){
    if(inputText(s.rows[y]?.[x]||'').startsWith('='))
      throw Error('Remove the formula at '+s.name+'!'+ref(x,y)+' before replacing the linked result.');
  }
  if(t)updateQueryTable(t,data);
  else updateQuerySheet(s,data);
}
function refreshChangeList(scope,review){
  const direct=[],other=[];
  const {target,frame,test}=review;
  const [l,t]=target.range;
  const {rows,cols}=transformShape(frame);
  const next=[l,t,l+cols-1,t+rows];
  let newErrors=0,clearedErrors=0;
  for(const i of scope.tabs()){
    const left=model.results[i].cells,right=test.results[i].cells;
    const currentFilter=model.filteredRows[i],proposedFilter=test.filteredRows[i];
    agentRequire(currentFilter.size===proposedFilter.size&&[...currentFilter].every(k=>proposedFilter.has(k)),
      'This refresh changes which rows are visible. Clear the filters and review again.');
    function check(key,a,b){
      if(a?.type===b?.type&&a?.text===b?.text)return;
      const x=key%maxCols,y=Math.floor(key/maxCols);
      if(!scope.visible(i,x,y,test))return;
      if(a?.type!==16&&b?.type===16)newErrors++;
      if(a?.type===16&&b?.type!==16)clearedErrors++;
      const output=i===target.i&&(inRect(x,y,target.range)||inRect(x,y,next));
      (output?direct:other).push(auditId(i,x,y));
    }
    for(const [key,cell] of left)check(key,cell,right.get(key));
    for(const [key,cell] of right)if(!left.has(key))check(key,undefined,cell);
  }
  direct.sort((a,b)=>a-b);other.sort((a,b)=>a-b);
  return {direct,other,newErrors,clearedErrors,changed:direct.length+other.length};
}
function reviewAgentRefresh(args){
  agentCheckCalc();
  agentRequire(!refreshingQueries,'Finish the current refresh before starting a review.');
  const scope=agentScope(),{target,result,frame}=agentRefreshReview(scope,args);
  const copy=cloneWithSnapshots(book),now=model.lastCalculation;
  const test=withAgentWorkbook(copy,model,()=>{
    writeRefreshResult(args,frame);
    return freshModel(null,now);
  });
  const review={owner:book,baseline:model,revision:storageState.latest,args:{...args},now,target,result,frame,copy,test};
  return Object.assign(review,refreshChangeList(scope,review));
}
function checkRefreshRevision(review){
  agentRequire(book===review.owner&&model===review.baseline&&storageState.latest===review.revision&&
    model.lastCalculation===review.now&&!refreshingQueries,'The workbook changed. Preview the refresh again.');
}
function runRefreshChecks(review){
  const {changed,newErrors,clearedErrors}=review;
  return reviewCopyChecks(review,checkRefreshRevision,{kind:'refresh',edits:review.direct.length,changed,newErrors,clearedErrors});
}
function reviewCopyChecks(review,checkRevision,{kind,edits,changed,newErrors,clearedErrors}){
  const gate=review.requirement;
  agentRequire(gate?.job,'Choose a recipe of workbook checks.');
  delete gate.results;
  checkRevision(review);
  const session=agentGateSession(gate);
  session.recipes.assertions(gate.job);
  const before=agentBatch.replay(session,gate.job);
  const after=withAgentWorkbook(review.copy,review.test,()=>agentBatch.replay(agentGateSession(gate),gate.job));
  const results={kind,edits,changed,newErrors,clearedErrors,before,after};
  const summary=agentBatch.proposal(results,true);
  gate.results=results;
  return summary;
}
function refreshReviewPage(review,ids,start,size){
  const points=ids.slice(start,start+size).map(id=>({...auditPoint(id),id}));
  const next=withAgentWorkbook(review.copy,review.test,()=>points.map(p=>agentValue(p)));
  return points.map((p,j)=>({address:agentAddress(p.i,p.x,p.y),before:agentValue(p),after:next[j]}));
}
async function applyReviewedRefresh(review,signal){
  checkRefreshRevision(review);
  const conflict='This result no longer matches the preview. Review the refresh again.';
  const gate=review.requirement;
  if(gate)agentRequire(gate.results?.after.checks.ok,'The refreshed workbook must pass the selected checks.');
  const {target,frame}=agentRefreshReview(agentScope(),review.args);
  agentRequire(sameAgentData(frame,review.frame),conflict);
  // Compute again with the normal worker and check for races before writing.
  const runtime=transformationSession({signal,owner:target.t||target.s,now:review.now,workbookOnly:true});
  const verified=await runtime.run(target.plan);
  runtime.currentRevision();
  checkRefreshRevision(review);
  agentRequire(sameAgentData(frame,verified)&&review.requirement===gate,conflict);
  if(gate){
    agentRequire(gate.results?.after.checks.ok&&
      agentBatch.verify(gate.results.before,agentBatch.replay(agentGateSession(gate),gate.job)).identical,conflict);
  }
  change(()=>writeRefreshResult(review.args,verified),false,null,()=>{
    agentRequire(sameAgentResults(review.test,model),'The live recalculation differed. The refresh was rolled back.');
    if(gate){
      const after=agentBatch.replay(agentGateSession(gate),gate.job);
      agentRequire(after.checks?.ok&&agentBatch.verify(gate.results.after,after).identical,
        'The applied checks differ from the preview. The refresh was rolled back.');
    }
  },review.now);
}
