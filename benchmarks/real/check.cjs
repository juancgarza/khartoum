// Audit the released case ledger without downloading third-party workbooks.
'use strict';
const fs=require('node:fs'),path=require('node:path'),crypto=require('node:crypto');
const assert=require('node:assert/strict');
const report=require('../results/verified.json');
const {engines,summarize}=require('./summary.cjs');
const {loadModel}=require('../../khartoum/web/model-node.cjs');
const sha=b=>crypto.createHash('sha256').update(b).digest('hex');
const app=fs.readFileSync(path.resolve(__dirname,'../../khartoum/Khartoum.html'));
assert.equal(report.browser.appSha256,sha(app));
assert.equal(report.engines.khartoum.version,report.browser.wasmSha256);
assert.equal(report.browser.wasmSha256,loadModel().sha256);
assert.equal(report.dataset.sha256,'10ef893dd29cb13ab97143ea787e68cdc9574a13873ab9a54e50b31dc03fc949');
assert.equal(report.browser.sha256,report.dataset.sha256);
const {cases,summary:s,protocol}=report;
assert.deepEqual(summarize(report),s);
assert.equal(s.corpus.formulas,41269);
assert.equal(s.screened.files,126);
assert.equal(s.screened.formulas,11729);
assert.equal(s.numericCandidates,90);
assert.equal(s.corpus.files,s.screened.files+Object.entries(s.structural).reduce((a,[k,n])=>a+(k==='included'?0:n),0));
assert.deepEqual(cases.map(c=>c.sha256),cases.map(c=>c.sha256).sort());
const reserved=['arrayOrDataTable','arrayConstant','date1904','specialLiteral','external','definedName',
  'structuredOrLinked','volatileOrLinked','unresolvableShared','missingCache','sparseFootprint','noFormulas'];
for(const c of cases){
  assert(Object.keys(c).every(k=>['id','file','bytes','formulas','cells','cached','sheets','sha256','excluded',
    'numericEdit','open','checks','editPosition','times'].includes(k)));
  assert.match(c.file,/^(1_[\w-]+_)?golden\.xlsx$/);
  assert.equal(c.open.status==='opened',Number.isFinite(c.open.elapsed));
  if(c.excluded){
    assert(reserved.includes(c.excluded));
    assert(!c.checks&&!c.times&&!c.editPosition);
    continue;
  }
  assert.equal(c.numericEdit,!!c.editPosition);
  const eligible=engines.every(k=>c.checks.engines[k].live&&c.checks.engines[k].matched===c.formulas);
  if(!eligible)assert(!c.times);
  if(eligible&&!c.times)assert.equal(c.checks.load,'engineMismatch');
  if(c.checks.changed){
    assert(eligible&&c.times&&c.editPosition);
    assert(c.checks.changed>0&&c.checks.changed<=c.formulas);
  }
}
const ledger=report.engines;
for(const e of engines){
  const runs=ledger[e].sessions;
  assert.deepEqual(runs.map(s=>s.order.indexOf(e)).sort(),[0,1,2]);
  assert.equal(runs.reduce((a,b)=>a+b.repeats,0),protocol.repeats);
  assert.equal(runs.reduce((a,b)=>a+b.warmups,0),protocol.warmups);
  for(const [i,{order}] of runs.entries()){
    assert.deepEqual(order,engines.slice().sort((a,b)=>Date.parse(ledger[a].sessions[i].timestamp)-Date.parse(ledger[b].sessions[i].timestamp)));
  }
}
for(const [op,group] of Object.entries(s.times))for(const e of engines){
  const a=cases.filter(c=>c.times?.[e][op]).map(c=>c.times[e][op].slice().sort((x,y)=>x-y)[(protocol.repeats-1)/2]).sort((x,y)=>x-y);
  const med=(a[Math.floor((a.length-1)/2)]+a[Math.floor(a.length/2)])/2;
  assert.equal(group[e].median,med);
  assert.equal(group[e].p95,a[Math.ceil(.95*a.length)-1]);
}
for(const [key,g] of Object.entries({all:s,...s.groups})){
  const records=cases.filter(r=>r.checks&&(key==='all'||key===(r.formulas<10?'small':r.formulas<100?'medium':'large')));
  assert.equal(records.length,g.screened.files);
  for(const op of ['load','edit']){
    const shared=records.filter(r=>r.times?.khartoum[op]);
    assert.equal(shared.length,g[op].files);
    const best=shared.map(r=>engines.map(e=>({key:e,
      value:r.times[e][op].slice().sort((a,b)=>a-b)[(protocol.repeats-1)/2]})).sort((a,b)=>a.value-b.value));
    for(const e of engines)assert.equal(g.fastest[op][e],best.filter(a=>a.some(x=>x.key===e&&x.value===a[0].value)).length);
  }
}
console.log('Verified the public case ledger, membership, three orders, raw timings, Wasm and offline HTML.');
