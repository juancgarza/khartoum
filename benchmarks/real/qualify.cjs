// Freeze the paired samples before collecting any published timings.
// The private plan includes values used for validation. Receipts never do.
'use strict';
const {engines,manifest,pool,data,read,write,compare,distinct,assert,runtime}=require('./common.cjs');

function agree(vectors,n){
  return vectors.every((v,i)=>v?.length===n&&vectors.slice(i+1).every(w=>compare(v,w)===n));
}
function qualify(){
  const inputs=Object.fromEntries(engines.map(e=>[e,read('validation/'+e)]));
  const versions=Object.fromEntries(engines.map(e=>[e,inputs[e].version]));
  assert.equal(versions.khartoum,runtime.sha256,'Screen the release Wasm first');
  const plan={sha256:manifest.sha256,versions,warmups:1,repeats:9,cases:{},screen:{}};
  for(const e of engines)assert.equal(Object.keys(inputs[e].cases).length,pool.length);
  for(const {id,formulas} of pool){
    const spec=data(id),expected=spec.expected.map(row=>row[3]);
    assert.equal(formulas,expected.length);
    const checks=engines.map(e=>inputs[e].cases[id]);
    const audit=plan.screen[id]={engines:{},load:null,edit:null};
    for(const [idx,e] of engines.entries()){
      const check=checks[idx];
      audit.engines[e]={live:!!check.live,matched:compare(check.before,expected),failed:!!check.failed};
    }
    if(checks.some(a=>a.failed))audit.load='evaluationFailed';
    else if(checks.some(a=>!a.live))audit.load='inputMismatch';
    else if(checks.some(a=>compare(a.before,expected)!==formulas))audit.load='cacheMismatch';
    else if(!agree(checks.map(a=>a.before),formulas))audit.load='engineMismatch';
    if(audit.load){
      audit.edit='loadExcluded';
      continue;
    }
    const target=plan.cases[id]={witness:formulas-1};
    if(!spec.edit)audit.edit='noNumericInput';
    else if(!agree(checks.map(a=>a.after),formulas))audit.edit='editMismatch';
    else if(!agree([expected,...checks.map(a=>a.reset)],formulas))audit.edit='resetMismatch';
    else{
      const diffs=checks.map(a=>distinct(a.before,a.after));
      if(!diffs.every(x=>x.length&&x.length===diffs[0].length&&x.every((v,i)=>v===diffs[0][i]))){
        audit.edit=diffs.every(x=>x.length===0)?'noResultChanged':'differentChanges';
      }else{
        target.witness=diffs[0][0];
        target.after=checks[0].after;
        audit.changed=diffs[0].length;
      }
    }
  }
  return plan;
}
if(require.main===module){
  const plan=qualify();
  write('plan',plan);
  const checks=Object.values(plan.screen);
  for(const e of engines){
    const vals=pool.map(m=>[plan.screen[m.id].engines[e],m.formulas]);
    console.log(e,'preserved',vals.filter(([x])=>x.live).length,'matched',vals.filter(([x,n])=>x.live&&x.matched===n).length,
      'files,',vals.reduce((sum,[x])=>sum+x.matched,0),'formula results');
  }
  console.log('Eligible',Object.keys(plan.cases).length,'loads,',checks.filter(c=>c.changed).length,'edits');
  for(const k of ['load','edit'])console.log(k,checks.reduce((o,c)=>{const v=c[k]||'included';o[v]=(o[v]||0)+1;return o},{}));
}
module.exports={qualify,agree};
