// The production allocator uses subset weights in Blood. This independent
// check explicitly walks every order of input changes (at most 120).
import assert from 'node:assert/strict';
const counts=[1,1,2,6,24,120];
const close=(a,b,epsilon=1e-9)=>Number.isFinite(a)&&Number.isFinite(b)&&
  Math.abs(a-b)<=epsilon*Math.max(1,Math.abs(a),Math.abs(b));
function validateExplanation(r,first,second){
  const {basis,inputs,combinations,orders,calculations,cells,formulas,items,trials,difference,
    earlier,current,residual,savedResults}=r;
  assert.equal(basis,'recalculated');
  assert.equal(r.verified,true);
  assert(Number.isInteger(inputs)&&inputs>=0&&inputs<=5);
  assert.equal(orders,counts[inputs]);assert.equal(items.length,inputs);
  assert.equal(combinations,2**inputs);assert.equal(trials.length,combinations);
  assert.equal(calculations,2*combinations);
  assert(Number.isInteger(cells)&&Number.isInteger(formulas)&&cells<=4096&&formulas>0&&formulas<=cells);
  const all=combinations-1;
  for(const [mask,t] of trials.entries()){
    assert.equal(mask,t.mask);assert(Number.isFinite(t.result)&&t.earlierResult===t.result);
  }
  assert(earlier===trials[0].result&&current===trials[all].result&&close(difference,current-earlier,1e-12));
  const floor=Math.max(1,Math.abs(difference));
  assert(Math.abs(residual)<=1e-12*floor);
  const effects=items.map(()=>[]),steps=Array(inputs);
  function walk(mask){
    if(mask===all){
      for(let j=0;j<inputs;j++)effects[j].push(steps[j]);
      return;
    }
    for(let j=0;j<inputs;j++){
      const bit=1<<j;
      if(mask&bit)continue;
      const next=mask|bit;
      steps[j]=trials[next].result-trials[mask].result;
      walk(next);
    }
  }
  walk(0);
  let total=0,scale=0;
  const revised=items.filter(it=>it.currentType==='formula'||it.earlierType==='formula');
  const calendar=r.resultType!=null;
  if(calendar){
    assert(['time','date'].includes(r.resultType));
    assert(['1900','1904'].includes(r.dateSystem));
    assert.equal(r.unit,'days');
  }else assert(r.dateSystem===undefined&&r.unit===undefined);
  const definition=revised[0];
  const replacement=definition&&definition.currentType!==definition.earlierType?
    (definition.currentType==='formula'?'added':'removed'):undefined;
  assert.equal(r.replacement,replacement);
  if(replacement){
    assert.notEqual(definition.address,r.address);
    assert.equal(definition.earlier,null);assert.equal(definition.current,null);
  }
  assert.equal(revised.length,Number(r.revisedFormula!=null));
  assert.equal(revised[0]?.address,r.revisedFormula);
  assert.equal(new Set(items.map(row=>row.address)).size,inputs);
  for(const [j,it] of items.entries()){
    const path=it.path;
    assert.equal(path[0],it.address);assert.equal(path.at(-1),r.address);
    assert(path.length<=25&&new Set(path).size===path.length);
    for(const side of ['earlier','current']){
      const type=it[side+'Type'];
      assert(['number','logical','text','date','time','blank','formula'].includes(type));
      if(!['number','logical'].includes(type)||it===definition)assert.equal(it[side],null);
      else if(type==='number')assert(Number.isFinite(it[side]));
      else assert.equal(typeof it[side],'boolean');
    }
    const v=effects[j];
    assert.equal(v.length,orders);
    const min=Math.min(...v),max=Math.max(...v);
    assert(close(it.low,min,1e-12)&&close(it.high,max,1e-12));
    assert(close(it.alone,trials[1<<j].result-earlier,1e-12));
    assert.equal(it.reverted,trials[all^(1<<j)].result);
    const average=v.reduce((n,t)=>n+t,0)/v.length;
    // Use the largest step for scale when positive and negative effects
    // nearly cancel. No search for a different qualifying formula.
    assert(Math.abs(average-it.effect)<=1e-12*Math.max(1,Math.abs(min),Math.abs(max)));
    total+=it.effect;scale+=Math.abs(it.effect);
  }
  assert(Math.abs(total+residual-difference)<=1e-12*Math.max(scale,floor));
  let matched=0,exact=0,unavailable=0;
  for(const [k,cache,value] of [['earlier',first,earlier],['current',second,current]]){
    const match=close(cache,value);
    if(savedResults[k]==='unavailable')unavailable++;
    else assert.equal(savedResults[k],cache===value?'matched':match?'close':'different');
    matched+=Number(match);
    exact+=Number(cache===value);
  }
  return {status:'verified',inputs,combinations,orders,calculations,cells,formulas,matched,exact,unavailable,
    revised:revised.length,changed:Number(earlier!==current),
    dates:Number(r.resultType==='date'),times:Number(r.resultType==='time'),
    added:Number(replacement==='added'),removed:Number(replacement==='removed'),
    calendarBoth:Number(calendar&&matched===2),replacementBoth:Number(!!replacement&&matched===2)};
}
export {validateExplanation,counts};
