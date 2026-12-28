// On a changed result ask to reach or cross the earlier result in the
// direction from current to earlier. The tool gets no trial outcomes or
// solution from this independent ranking.
import assert from 'node:assert/strict';
const targetTotals=['attempted','considered','qualifying','skipped','blocked','unreachable','proposed',
  'edits','single','exact','checks','both','revised'];
function rankTargets(data){
  const current=data.current,goal=data.earlier;
  const relation=goal>current?'at_least':'at_most';
  const eligible=data.trials.filter(({mask})=>data.items.every((item,j)=>item.currentType!=='formula'&&item.earlierType!=='formula'||mask&(1<<j)));
  const ranked=eligible.filter(t=>goal>current?t.result>=goal:t.result<=goal).map(t=>{
    const edits=[],checks=[];
    for(const [j,item] of data.items.entries()){
      if(item.currentType==='formula'||item.earlierType==='formula')continue;
      const restore=!(t.mask&(1<<j)),address=item.address;
      if(restore)edits.push({address,from:item.current,to:item.earlier});
      checks.push({address,expected:restore?item.earlier:item.current});
    }
    checks.push({address:data.address,expected:t.result});
    return {...t,edits,checks};
  });
  ranked.sort((a,b)=>a.edits.length-b.edits.length||Math.abs(a.result-goal)-Math.abs(b.result-goal)||b.mask-a.mask);
  return {goal,relation,eligible,ranked};
}
function checkTarget(session,data,receipt,ToolError){
  if(!data?.canRestore||data.earlier===data.current)return null;
  const {goal,relation,eligible,ranked}=rankTargets(data);
  const {address,earlier,current}=data;
  const response=session.call('preview_restore',{address,includeFormula:true,includeReplacement:true,includeCalendar:true,goal,relation});
  const {search,inputs,proposal,checks}=response;
  const {skipped,status}=search;
  assert.equal(search.address,address);
  assert.equal(search.goal,goal);assert.equal(search.relation,relation);
  assert.equal(search.earlier,earlier);assert.equal(search.current,current);
  assert.equal(search.considered,eligible.length);assert.equal(search.qualifying,ranked.length);
  assert.equal(search.minimum,Math.min(...eligible.map(t=>t.result)));
  assert.equal(search.maximum,Math.max(...eligible.map(t=>t.result)));
  assert.deepEqual(search.savedResults,data.savedResults);
  for(const k of ['revisedFormula','replacement','unit','dateSystem','resultType'])assert.equal(search[k],data[k]);
  assert(Number.isInteger(skipped)&&skipped>=0&&skipped<=ranked.length);
  const counts={attempted:1,considered:eligible.length,qualifying:ranked.length,skipped,
    blocked:0,unreachable:0,proposed:0,single:0,edits:0,checks:0,exact:0,both:0,revised:0};
  // A cheaper candidate may be bypassed only if a separate input
  // preview or proposal check also rejects it.
  for(const candidate of ranked.slice(0,skipped)){
    const edits=candidate.edits.map(({address,to:value})=>({address,value}));
    try{
      const preview=session.call('preview_inputs',{edits,watch:[address]});
      if(preview.newErrors)continue;
      const job={format:'khartoum.recipe/v1',steps:[{tool:'check_cells',args:{checks:candidate.checks}}]};
      assert(!session.checkPlan(preview.proposal,job).after.checks.ok,'A skipped candidate passed every check.');
    }catch(error){if(!ToolError||!(error instanceof ToolError))throw error}
  }
  const best=ranked[skipped];
  if(!best){
    assert.equal(status,ranked.length?'blocked':'unreachable');
    assert.equal(proposal,null);assert.equal(checks,null);
    counts[status]=1;
    return counts;
  }
  assert.equal(status,'proposed');
  assert.equal(search.result,best.result);assert.equal(search.choice,best.mask+1);
  assert.equal(proposal.format,'khartoum.proposal/v1');
  assert.deepEqual(proposal.edits,best.edits);assert.deepEqual(inputs,best.edits);
  assert.deepEqual(proposal.watch,[{address,from:{type:'number',value:current},to:{type:'number',value:best.result}}]);
  const test={checks:best.checks};
  assert.deepEqual(checks,{format:'khartoum.recipe/v1',steps:[{tool:'check_cells',args:test}]});
  const fresh=session.checkPlan(proposal,checks);
  assert.equal(fresh.edits,best.edits.length);
  assert.equal(fresh.changed,response.changed);assert.equal(fresh.newErrors,0);
  assert.equal(fresh.after.checks.checked,test.checks.length);
  assert.equal(fresh.before.checks.failed,best.edits.length+1);
  assert.equal(fresh.after.checks.passed,test.checks.length);
  const original=session.call('check_cells',test);
  assert.deepEqual(original,fresh.before.steps[0].result);
  assert.equal(original.items.at(-1).actual.value,current);
  return {...counts,proposed:1,single:Number(best.edits.length===1),edits:best.edits.length,
    checks:test.checks.length,exact:Number(best.result===goal),both:Number(receipt.matched===2),
    revised:Number(!!data.revisedFormula)};
}
function validateTargetTotals(t,changed,both,revised){
  assert.deepEqual(Object.keys(t).sort(),targetTotals.toSorted());
  for(const k of targetTotals)assert(Number.isSafeInteger(t[k])&&t[k]>=0);
  assert.equal(t.attempted,t.proposed+t.unreachable+t.blocked);
  assert(t.attempted<=changed&&t.both<=Math.min(both,t.proposed));
  assert(t.unreachable+t.revised<=revised&&t.revised<=t.proposed);
  assert(t.considered>=2*t.attempted&&t.considered<=32*t.attempted);
  assert(t.qualifying>=t.skipped+t.proposed&&t.qualifying<=t.considered-t.attempted);
  assert(t.skipped>=t.blocked&&t.exact<=t.proposed&&t.single<=t.proposed);
  assert(t.edits>=2*t.proposed-t.single&&t.edits<=5*t.proposed-4*t.single);
  assert(t.edits+t.proposed<=t.checks&&t.checks<=6*t.proposed);
}
export {rankTargets,checkTarget,validateTargetTotals,targetTotals};
