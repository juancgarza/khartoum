import assert from 'node:assert/strict';
import {test} from 'node:test';
import {baseline,links,dates,issues,verifyIssues} from './corpus-score.mjs';

const build=(references,changes={},source={})=>({
  source:{references,externalBooks:0,volatile:0,upstream:true,...source},
  result:{load:true,calculated:true,saved:true,reopened:true,checked:references,matched:references,exact:references,
    formulas:2,roundtrip:{results:8,same:8,exact:8,added:0,tabs:0,shapes:0,changed:0,retained:2,newFormulas:0},...changes}
});
test('A failed reader stays in the denominator and an empty cache never counts as a perfect file',()=>{
  const a=build(3,{matched:2,exact:1,savedErrors:1,sameErrors:1,newErrors:1});
  const b=build(1,{}, {externalBooks:1});
  b.result.roundtrip.exact=7;
  const c=build(0,{}, {volatile:1});
  const d=build(5,{}, {volatile:4,externalBooks:2,upstream:false});
  d.result={failure:'timeout'};
  const summary=baseline([a,b,c,d]);
  assert.deepEqual([summary.checked,summary.untested,summary.matched,summary.exact],[9,5,3,2]);
  assert.deepEqual([summary.files,summary.withAnswers,summary.allMatched,summary.allExact],[4,3,1,1]);
  assert.deepEqual(Object.values(summary.strata).map(s=>s.files),[1,1,1,1]);
  assert.deepEqual([summary.common.files,summary.common.checked],[3,4]);
  assert.deepEqual([summary.failures,summary.roundtrip.stable,summary.roundtrip.strict],[1,3,2]);
  assert.deepEqual([summary.newErrors,summary.savedErrors,summary.sameErrors],[1,1,1]);
});
test('An exact count cannot exceed the tolerance count or include an unavailable formula',()=>{
  assert.throws(()=>baseline([build(1,{exact:2})]));
  assert.throws(()=>baseline([build(1,{unavailable:1})]));
  assert.throws(()=>baseline([build(1,{sameErrors:1})]));
  assert.throws(()=>baseline([build(1,{newErrors:1})]));
  assert.throws(()=>baseline([build(1,{checked:0,matched:0,exact:0})]));
  assert.throws(()=>baseline([build(1,{savedErrors:1,errorsToValues:1})]));
});
test('Changed text, lost or new spills and tab changes make a round trip unstable',()=>{
  const rows=['shapes','changed','tabs','newFormulas','added'].map(key=>{
    const row=build(2);
    row.result.roundtrip[key]=1;return row;
  });
  const lost=build(2);lost.result.roundtrip.retained--;
  const missing=build(2);missing.result.roundtrip.exact--;missing.result.roundtrip.same--;
  const report=baseline([...rows,lost,missing]).roundtrip;
  assert.equal(report.stable,0);assert.equal(report.strict,0);assert.equal(report.retained,13);
});
const evidence={status:'complete',lead:'none',actions:['errors','links','excel'],unavailable:0};
const review=item=>({source:{externalValues:3},result:{review:{unchanged:true,investigation:evidence,...item}}});
const preview=()=>review({linked:2,sources:1,values:3,rewritten:2,unresolved:0,unrecorded:0,private:'never export',
  effects:{changed:3,clearedErrors:1,newErrors:0,downstream:1},
  comparison:{checked:4,before:2,after:3,improved:1,regressed:0,changedMismatches:1,savedErrorsToValues:1}});
test('Saved sources count gains, lost matches and remaining conflicts independently of blocked reviews',()=>{
  const a=preview(),b=preview(),c=preview();
  Object.assign(b.result.review.comparison,{before:3,regressed:1});
  c.result.review.comparison=null;
  const result=links([a,b,c,review({linked:3,blocked:'calculation'}),review({linked:0}),{source:{},result:{failure:'load'}}]);
  assert.deepEqual([result.files,result.failures,result.unchanged,result.blocked],[6,1,5,1]);
  assert.deepEqual(result.blockedBy,{calculation:1});
  assert.deepEqual([result.withVisibleLinks,result.withPreview,result.matches.files],[4,3,2]);
  assert.deepEqual([result.gained,result.lost,result.matches.before,result.matches.after,result.matches.savedErrorsToValues],[1,1,5,6,2]);
  assert(!JSON.stringify(result).includes('never export'));
  assert.throws(()=>links([review({blocked:'private name'})]));
  assert.throws(()=>links([review({unchanged:false})]));
  const bad=preview();bad.result.review.comparison.after=4;
  assert.throws(()=>links([bad]));
});
test('A net gain can hide a lost match in the same file',()=>{
  const row=(before,improved,regressed)=>{
    const a=preview();
    a.result.review.comparison={checked:6,before,after:before+improved-regressed,
      improved,regressed,changedMismatches:regressed,savedErrorsToValues:0};
    return a;
  };
  const r=links([row(1,2,0),row(2,2,1),row(2,1,1),row(2,0,0),row(3,0,1)]);
  assert.deepEqual([r.gained,r.equal,r.fewer,r.mixedGains,r.lost],[2,2,1,1,3]);
  assert.equal(r.matches.regressed,3);
  const bad=row(3,0,1);
  bad.result.review.comparison.changedMismatches=0;
  assert.throws(()=>links([bad]));
  assert.throws(()=>links([row(3,4,1)]));
  assert.throws(()=>links([row(2,.5,.5)]));
});
test('A date recommendation must improve the same set without losing a match',()=>{
  const suggestion={checked:4,matched:4,improved:2,regressed:0,dateOrder:'DMY',calendar:'es'};
  const item=s=>review({reason:'suggested',checked:4,matched:2,suggestion:{...suggestion,...s}});
  const result=dates([item(),review({reason:'no_gain',checked:2,matched:1}),review({reason:'empty'})]);
  assert.equal(result.suggested,1);assert.equal(result.fullyMatched,1);
  assert.deepEqual(result.choices,{'DMY / es':1});
  for(const s of [{regressed:1},{checked:5},{improved:0},{calendar:'private'}])assert.throws(()=>dates([item(s)]));
  assert.throws(()=>dates([review({reason:'private'})]));
});

const trace=(changes={})=>({status:'checked',target:13,checked:71,issues:13,groups:2,starts:4,cycles:0,
  shared:5,links:15,partial:false,leads:1,routes:14,hops:27,clipped:0,members:8,...changes});
test('Traces separate error and saved populations and retain blocked, hidden and missing cases',()=>{
  const a=review({errors:trace({private:'keep out'}),saved:{status:'empty'}});
  const b=review({errors:trace({partial:true,target:14}),saved:trace({leads:0})});
  const c=review({errors:{status:'capacity',target:50001},saved:{status:'unstable',target:1}});
  const result=issues([a,b,c,{result:{failure:'timeout'}}]);
  assert.equal(result.files,4);assert.equal(result.failures,1);assert.equal(result.unchanged,3);
  assert.equal(result.investigation.noLeadComplete,3);
  assert.equal(result.errors.target,50028);assert.equal(result.errors.issues,26);
  assert.equal(result.errors.withLeads,2);assert.equal(result.errors.partial,1);
  assert.equal(result.errors.refused.capacity,1);
  assert.equal(result.saved.empty,1);assert.equal(result.saved.target,14);assert.equal(result.saved.issues,13);
  assert.doesNotMatch(JSON.stringify(result),/private|keep out/);
  for(const [name,value] of Object.entries({issues:50029,partial:7,withLeads:0,routes:0,hops:500,shared:19})){
    const copy=structuredClone(result);copy.errors[name]=value;assert.throws(()=>verifyIssues(copy));
  }
});
test('Trace evidence rejects a bad partition, hidden mismatch without a warning, or unrecognized refusal',()=>{
  for(const patch of [{groups:5},{starts:9},{links:1},{target:14},{members:9},{routes:9},{status:'unexpected'},{hops:0.5}]){
    assert.throws(()=>issues([review({errors:trace(patch),saved:{status:'empty'}})]));
  }
  assert.throws(()=>issues([review({errors:{status:'empty'},saved:{status:'empty'}})]));
  assert.throws(()=>issues([review({errors:trace(),saved:trace()})]));
});

test('Modern spill evidence stays separate from the scalar XML fallback, including failed files',()=>{
  const r=build(5,{savedErrors:5,matched:1,exact:1,sameErrors:1,richSpills:3,richMatches:2,richEdges:1});
  const failed=build(2,{});failed.result={failure:'timeout',richSpills:2};
  const result=baseline([r,failed]);
  assert.deepEqual(result.spillEvidence,{files:2,checked:5,matched:2,edge:1});
  assert.deepEqual([result.checked,result.matched,result.sameErrors,result.untested],[7,1,1,2]);
  for(const bad of [{richEdges:3},{richMatches:4},{richSpills:5,richMatches:5},{richMatches:-1}]){
    assert.throws(()=>baseline([{...r,result:{...r.result,...bad}}]));
  }
});

test('Investigation receipts need supported, unique actions, calendar consent and a consistent stop',()=>{
  const sample=each=>review({errors:trace(),saved:{status:'empty'},investigation:{...evidence,...each}});
  const reached={lead:'input',actions:['errors','error_path','links'],extra:'private'};
  const r=issues([sample(reached),sample({status:'limited',unavailable:1}),
    sample({status:'blocked',actions:[]})]).investigation;
  assert.deepEqual(r.status,{complete:1,limited:1,blocked:1});
  assert.equal(r.steps,6);assert.equal(r.noLeadComplete,0);assert.equal(r.leads.input,1);
  assert(!JSON.stringify(r).includes('private'));
  for(const bad of [{actions:['errors','links','excel','dates']},{actions:['errors','links','links']},
    {actions:['errors','saved_path','links']},{status:'other'},{lead:'spill'},{lead:'cell text'},{unavailable:1}]){
    assert.throws(()=>issues([sample(bad)]));
  }
  const baseline={reason:'suggested',checked:4,matched:2,
    suggestion:{checked:4,matched:4,improved:2,regressed:0,dateOrder:'MDY',calendar:'sv'}};
  const trial={...evidence,lead:'dates',actions:[...evidence.actions,'differences','saved_path','dates'],tried:true};
  const report=dates([review({...baseline,investigation:trial}),review(baseline)]);
  assert.equal(report.investigation.suggested,1);assert.equal(report.suggested,2);
  assert.throws(()=>dates([review({...baseline,investigation:{...trial,tried:false}})]));
});
