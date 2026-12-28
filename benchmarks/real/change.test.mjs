import {test} from 'node:test';
import assert from 'node:assert/strict';
import {rankTargets,checkTarget,validateTargetTotals} from './change-target.mjs';
import {windowFor,validateMap} from './change-map.mjs';
import {validateExplanation} from './change-proof.mjs';
import {aggregate,validateSummary} from './change-score.mjs';
import {select} from './change-cases.mjs';

test('Choose the first differing numeric cell by normalized sheet name and position, independently of tab order',()=>{
  const files=new Map(),manifest=[],id=(k,v,role)=>k+v+role;
  function add(k,v,role,names,cells,options={}){
    const key=id(k,v,role);
    files.set(key,{hashMatch:true,references:cells.length,names,cells,...options});
    manifest.push({sha256:key,path:'root/'+k+'/'+v+'_'+k+'_'+role+'.xlsx'});
  }
  const A=['Zulu','Alpha'],B=['alpha','zulu'];
  const first=[[0,1,1,1],[1,9,1,2],[1,8,1,2],[1,7,1,1e10],[1,6,2,'one']];
  const next=[[1,1,1,2],[0,7,1,1e10+0.01],[0,8,1,4],[0,9,1,5],[0,6,2,'two']];
  add('X','2','answer',A,first);
  add('X','1','answer',B,next);
  add('X','2','input',B,next);
  add('X','1','input',A,first);
  add('X','3','answer',A,first,{hashMatch:false});
  add('X','3','input',B,next,{macro:true});
  add('Q','2','input',A,first);
  add('Q','1','input',A,first);
  add('Y','2','input',A,first);
  const rows=select(manifest,files,x=>x);
  assert.deepEqual(rows.map(t=>[t.family,t.kind,t.a,t.b,t.from,t.to,t.key]),[
    ['X','input','X1input','X2input',1,0,8],['X','edit','X1input','X1answer',1,0,8],
    ['X','edit','X2input','X2answer',0,1,8],['X','answer','X1answer','X2answer',0,1,8]]);
  assert.deepEqual(select(manifest.toReversed(),files,x=>x),rows);
});

function example(){
  // 2 × 3 to 4 × 5. The two orders contribute (6, 8) or (10, 4).
  const address='X!C1';
  const input=(addr,a,b,effect,low,high,alone,reverted)=>({address:addr,path:[addr,address],
    earlierType:'number',currentType:'number',earlier:a,current:b,effect,low,high,alone,reverted});
  return {address,verified:true,basis:'recalculated',inputs:2,calculations:8,orders:2,cells:3,formulas:1,
    earlier:6,current:20,residual:0,difference:14,combinations:4,savedResults:{earlier:'matched',current:'matched'},
    trials:[6,12,10,20].map((result,mask)=>({mask,result,earlierResult:result})),
    items:[input('X!A1',2,4,8,6,10,6,10),input('X!B1',3,5,6,4,8,4,12)]};
}
test('Check both directions, extrema and individual order effects independently of their sum',()=>{
  const proof=validateExplanation(example(),6,20);
  assert.equal(proof.exact,2);assert.equal(proof.matched,2);assert.equal(proof.changed,1);
  for(const breakIt of [
    r=>r.orders=1,r=>r.calculations=4,r=>r.basis='saved',r=>r.difference=0,r=>r.residual=0.0001,
    r=>r.trials.pop(),r=>r.trials[1].earlierResult=11,r=>r.trials[2].mask=3,r=>r.trials[1].result=Infinity,
    r=>{r.items[0].effect++;r.items[1].effect--},r=>r.items[0].high=9,r=>r.items[1].low=0,
    r=>r.items[0].alone=9,r=>r.items[1].reverted=11,r=>r.items[0].path.pop(),r=>r.items[0].earlierType='text',
    r=>r.savedResults.earlier='different',r=>r.revisedFormula='X!A1'
  ]){
    const r=example();breakIt(r);
    assert.throws(()=>validateExplanation(r,6,20));
  }
});
test('A successful paired recalculation can have no net change and disagree with a saved value',()=>{
  const r=example();
  Object.assign(r,{items:[],inputs:0,calculations:2,orders:1,combinations:1,trials:r.trials.slice(0,1),current:6,difference:0});
  r.savedResults.current='different';
  const trial={...validateExplanation(r,6,20),map:null,target:null};
  const aggregateRow=aggregate([{family:'x',a:'a',b:'b'},{family:'x',a:'a',b:'c'}],[trial,{status:'trace',map:null,target:null}]);
  assert.deepEqual([aggregateRow.verified,aggregateRow.changed,aggregateRow.matched,aggregateRow.both,aggregateRow.bothChanged],[1,0,1,0,0]);
  assert.deepEqual([aggregateRow.pairs,aggregateRow.files,aggregateRow.families,aggregateRow.explainedFamilies],[2,3,1,1]);
  assert.throws(()=>aggregate([],[trial]));
  assert.throws(()=>aggregate([{family:'x',a:'a',b:'b'}],[{...trial,changed:1}]));
});
test('The score keeps denied cases in the denominator and rejects partial or contradictory receipts',()=>{
  const p={...validateExplanation(example(),6,20),map:null,target:null};
  const pairs=Array.from({length:314},(_,i)=>({family:String(i%114),a:i*2,b:i*2+1}));
  const summary=aggregate(pairs,pairs.map((_,i)=>i%2?p:{status:'formula',map:null,target:null}));
  validateSummary(summary,'edit');
  assert.equal(summary.verified,157);assert.equal(summary.explainedFamilies,57);
  for(const update of [{pairs:157},{formulas:0},{byInputs:[]},{orders:1},{calculations:3},{exact:400},
    {statuses:{verified:157,timeout:157}},{bothChanged:1},{families:10},{files:5},{matched:313}]){
    assert.throws(()=>validateSummary({...summary,...update},'edit'));
  }
});

test('The same five by five window follows the selected cell at all four margins',()=>{
  const name="A1's!",w=16384,h=1048576;
  for(const [key,bounds,target] of [
    [0,'A1:E5','A1'],[w-1,'XEZ1:XFD5','XFD1'],
    [(h-1)*w,'A1048572:E1048576','A1048576'],[h*w-1,'XEZ1048572:XFD1048576','XFD1048576'],
    [8*w+7,'F7:J11','H9']
  ]){
    const window=windowFor(name,key);
    assert.equal(window.target,target);assert.equal(window.address,"'A1''s!'!"+target);
    assert.equal(window.range,"'A1''s!'!"+bounds);
    assert.equal(window.cells.length,25);assert(window.cells.includes(target));
  }
  for(const bad of [1.5,-1,h*w,NaN])assert.throws(()=>windowFor(name,bad));
});
function maps(){
  const values={formulas:1,matched:1,close:0,different:0,unavailable:0};
  const result=(address,kind)=>({address,kind,formulaChanged:false,valueChanged:true,
    newError:false,clearedError:false,numeric:kind==='result',passed:false});
  const plain={untrustedData:true,basis:'recalculated',range:'X!A1:E5',rule:'unchanged',requireSaved:false,
    savedResults:{earlier:values,current:values},tolerance:0,changed:3,inputs:2,formulas:0,results:1,numeric:1,
    changedValues:3,newErrors:0,clearedErrors:0,checked:25,failed:3,passed:22,ok:false,total:3,next:null,
    items:[result('X!A1','input'),result('X!B1','input'),result('X!C1','result')]};
  const full=structuredClone(plain);
  for(const [i,earlier,current] of [[0,2,4],[1,3,5],[2,6,20]]){
    Object.assign(full.items[i],{earlierType:'number',currentType:'number',earlier,current,difference:current-earlier});
  }
  return {window:windowFor('X',2),plain,full};
}
test('Independent range checks reject disclosures, omitted edits, duplicate locations and inconsistent amounts',()=>{
  const run=({window,plain,full},proof=example())=>validateMap(window,plain,full,proof,6,20);
  const result=run(maps());
  assert.equal(result.focusMatched,1);assert.equal(result.explainedChanged,1);
  const untraced=run(maps(),null);
  assert.equal(untraced.focusMatched,1);assert.equal(untraced.explainedChanged,0);
  for(const update of [
    m=>m.plain.items[0].earlier=2,m=>m.full.items[2].difference=9,m=>m.full.items[2].formula='secret',
    m=>m.plain.name='secret',m=>m.plain.items.pop(),m=>m.full.items[1].earlierType='date',
    m=>{for(const r of [m.plain,m.full])r.items[1].address='X!A1'},
    m=>{for(const r of [m.plain,m.full])r.items.reverse()},
    m=>{for(const r of [m.plain,m.full])r.items[2].address='X!C12'},
    m=>{for(const r of [m.plain,m.full])r.items[2].address='X!D1'},
    m=>{for(const r of [m.plain,m.full])r.items[2].newError=true},
    m=>{for(const r of [m.plain,m.full])r.checked=24},
    m=>{for(const r of [m.plain,m.full])r.savedResults.current.matched=2},
    m=>{for(const r of [m.plain,m.full])r.changedValues=2},
    m=>{m.full.items[2].current=19;m.full.items[2].difference=13}
  ]){
    const m=maps();update(m);assert.throws(()=>run(m));
  }
  const pair={family:'a',a:'a',b:'b'},r=validateExplanation(example(),6,20);
  const summary=aggregate([pair,pair,pair],[{...r,map:result,target:null},{...r,map:null,target:null},{status:'trace',map:untraced,target:null}]);
  assert.equal(summary.map.windows,2);assert.equal(summary.map.focusNumeric,2);
  assert.equal(summary.verified,2);assert.equal(summary.map.explainedChanged,1);
  assert.throws(()=>aggregate([pair],[{status:'trace',map:result,target:null}]));
  assert.throws(()=>aggregate([pair],[{...r,map:untraced,target:null}]));
  assert.throws(()=>aggregate([pair],[{...r,target:null,map:{...result,focusMatched:2}}]));
  assert.throws(()=>aggregate([pair],[{...r,target:null,map:{...result,ref:'secret'}}]));
});

test('Target rankings keep new formulas, break edit ties by distance and require a repeatable proposal',()=>{
  const data={...example(),canRestore:true};
  const {goal,relation,eligible,ranked}=rankTargets(data);
  assert.deepEqual([goal,relation,eligible.length,ranked[0].mask,ranked[0].edits.length],[6,'at_most',4,0,2]);
  const values=[1200,1440,960,1152,1125,1350,900,1080];
  const version={...data,earlier:1200,current:1080,items:[...structuredClone(data.items),{address:'D',currentType:'logical'}],
    trials:values.map((result,mask)=>({mask,result}))};
  assert.deepEqual(rankTargets(version).ranked.map(v=>v.mask),[5,1,0]);
  version.items[1].currentType='formula';
  assert.equal(rankTargets(version).eligible.length,4);
  assert.equal(rankTargets(version).ranked.length,0);
  const best=ranked[0],step={tool:'check_cells',args:{checks:best.checks}};
  const output={search:{address:data.address,earlier:6,current:20,goal,relation,minimum:6,maximum:20,
    status:'proposed',skipped:0,qualifying:1,choice:1,result:6,savedResults:data.savedResults,considered:4},
    proposal:{format:'khartoum.proposal/v1',edits:best.edits,
      watch:[{address:data.address,from:{type:'number',value:20},to:{type:'number',value:6}}]},
    checks:{format:'khartoum.recipe/v1',steps:[step]},inputs:best.edits,changed:3};
  const before={items:[{actual:{value:20}}]};
  const verdict={edits:2,changed:3,newErrors:0,before:{steps:[{result:before}],checks:{failed:3}},
    after:{checks:{checked:3,passed:3}}};
  const run=(result,review=verdict,live=before)=>checkTarget({
    call:name=>name==='preview_restore'?result:live,checkPlan:()=>review
  },data,{matched:2});
  const t=run(output);
  assert.equal(t.proposed,1);assert.equal(t.both,1);assert.equal(t.checks,3);
  validateTargetTotals(t,1,1,0);
  for(const change of [r=>r.search.choice++,r=>r.search.goal++,r=>r.proposal.edits.pop(),
    r=>r.proposal.watch[0].to.value++,r=>r.checks.steps[0].args.checks.pop(),r=>r.search.minimum++,
    r=>r.search.qualifying++,r=>r.search.skipped++]){
    const broken=structuredClone(output);change(broken);assert.throws(()=>run(broken));
  }
  assert.throws(()=>run(output,{...verdict,newErrors:1}));
  assert.throws(()=>run(output,verdict,{items:[{actual:{value:6}}]}));
  for(const wrong of [{skipped:1},{unreachable:1},{attempted:2},{exact:2},{edits:1},{checks:2},{address:'X!A1'}]){
    assert.throws(()=>validateTargetTotals({...t,...wrong},1,1,0));
  }
});

test('Calendar trials retain day units, original dates and map privacy independently of ordinary numeric matches',()=>{
  const r=Object.assign(example(),{resultType:'date',dateSystem:'1904',unit:'days'});
  const stats=validateExplanation(r,6,20);
  assert.deepEqual([stats.dates,stats.times,stats.calendarBoth],[1,0,1]);
  for(const bad of [{unit:'seconds'},{dateSystem:'1903'},{resultType:'text'}]){
    assert.throws(()=>validateExplanation({...r,...bad},6,20));
  }
  const {window,plain,full}=maps();
  for(const row of [plain,full]){row.numeric=0;row.items[2].numeric=false}
  const focus=full.items[2];
  Object.assign(focus,{earlierType:'date',currentType:'date',earlier:null,current:null});
  delete focus.difference;
  const run=()=>validateMap(window,plain,full,r,6,20);
  const m=run();
  assert.deepEqual([m.focusCalendar,m.explainedCalendar,m.explainedChanged,m.focusNumeric,m.focusMatched],[1,1,1,0,0]);
  assert.throws(()=>validateMap(window,plain,full,{...r,resultType:'time'},6,20));
  const pair={a:1,b:2,family:'x'};
  const row={...stats,map:m,target:null};
  assert.equal(aggregate([pair],[row]).calendarBoth,1);
  assert.throws(()=>aggregate([pair],[{...row,calendarBoth:0}]));
  assert.throws(()=>aggregate([pair],[{...row,times:1}]));
  assert.throws(()=>aggregate([pair],[{...row,map:{...m,focusCalendar:0}}]));
  focus.earlier=6;assert.throws(run);
});
test('A replacement consumes the only permitted definition change and stays fixed in independently ranked targets',()=>{
  for(const [earlierType,currentType,replacement] of [['formula','number','removed'],['text','formula','added']]){
    const r=example();
    Object.assign(r,{replacement,revisedFormula:'X!A1'});
    Object.assign(r.items[0],{earlierType,currentType,earlier:null,current:null});
    const stats=validateExplanation(r,6,20);
    assert.deepEqual([stats.revised,stats[replacement],stats.replacementBoth],[1,1,1]);
    assert.deepEqual(rankTargets(r).eligible.map(v=>v.mask),[1,3]);
    assert.throws(()=>validateExplanation({...r,replacement:undefined},6,20));
    assert.throws(()=>validateExplanation({...r,revisedFormula:'X!C1'},6,20));
    assert.throws(()=>validateExplanation({...r,replacement:replacement==='added'?'removed':'added'},6,20));
    Object.assign(r.items[0],{current:4});
    assert.throws(()=>validateExplanation(r,6,20));
  }
});
