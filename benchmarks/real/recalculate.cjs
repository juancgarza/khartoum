// Untimed development check using the original eligibility and comparison rules.
// Keep the timed ledger and its raw trials intact. Never copy input cells or
// their results into the new receipt.
'use strict';
const {makeKhartoum,trial}=require('./node.cjs');
const {manifest,pool,data,compare,distinct,assert,runtime,write}=require('./common.cjs');
const baseline=require('../results/verified.json');

function replay(dateOrder='MDY'){
  assert(['MDY','DMY'].includes(dateOrder));
  assert.equal(manifest.sha256,baseline.dataset.sha256);
  const published=new Map(baseline.cases.filter(r=>!r.excluded).map(r=>[r.id,r]));
  assert.equal(pool.length,published.size);
  const cases=[],summary={files:pool.length,complete:0,formulas:0,matched:0,resets:0};
  for(const {id,sha256} of pool){
    const prior=published.get(id),spec=data(id);
    assert.equal(prior.sha256,sha256);
    const goals=spec.expected.map(row=>row[3]);
    assert.equal(goals.length,prior.formulas);
    const r=trial(makeKhartoum(spec,dateOrder),spec,null);
    assert(r.live,'Input or formula lost in '+id);
    if(r.reset){
      assert.equal(distinct(r.before,r.reset).length,0,'Reset mismatch in '+id);
      summary.resets++;
    }
    const matched=compare(r.before,goals);
    const difference=matched-prior.checks.engines.khartoum.matched;
    cases.push({id,matched,difference,reset:!!r.reset});
    summary.matched+=matched;
    summary.formulas+=goals.length;
    if(matched===goals.length)summary.complete++;
    if(process.argv.includes('--verbose')&&(difference||goals.length!==matched)){
      console.log(id,matched+'/'+goals.length,'change',difference);
    }
  }
  return {dateOrder,sha256:manifest.sha256,wasmSha256:runtime.sha256,summary,cases};
}
if(require.main===module){
  const receipt=replay(process.argv.includes('--day-first')?'DMY':'MDY');
  console.log(receipt.dateOrder,receipt.summary);
  const regressed=receipt.cases.filter(c=>c.difference<0);
  if(regressed.length)console.warn('Fewer agreements on',regressed.map(c=>c.id));
  write('recalculated-'+receipt.dateOrder,receipt);
}
module.exports={replay};
