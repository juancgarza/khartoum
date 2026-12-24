'use strict';
const fs=require('node:fs'),path=require('node:path'),assert=require('node:assert/strict');
const baseline=require('../results/verified.json');
const output=path.join(__dirname,'../results/retention.json');
const source=process.argv.includes('--publish')?path.join(__dirname,'../.out/verified/retention.json'):output;
const receipt=JSON.parse(fs.readFileSync(source,'utf8'));
const {cases,...header}=receipt;
for(const key of ['chromium','appSha256','sha256','wasmSha256'])assert.equal(header[key],baseline.browser[key]);
assert.equal(Object.keys(cases).length,400);
const allowed=['stage','source','tabs','total','present','text','stable','altered','recomputed','controlFormulas'];
for(const x of baseline.cases){
  const c=cases[x.id];
  assert(c&&Object.keys(c).every(k=>allowed.includes(k)));
  if(c.stage!=='complete')continue;
  assert.equal(c.source,x.formulas);
  for(const k of ['present','text'])assert(c[k]>=0&&c[k]<=c.source);
  if(!x.excluded){
    assert.equal(c.altered,c.source);
    for(const k of ['stable','recomputed'])assert(c[k]>=0&&c[k]<=c.source);
  }else assert.equal(c.altered,undefined);
}
const tests=baseline.cases.filter(r=>!r.excluded).map(r=>cases[r.id]);
const all=Object.values(cases);
const locations=r=>r.tabs&&r.total===r.source&&r.present===r.source;
const n=(rows,condition)=>rows.filter(condition).length;
const total=(rows,key)=>rows.reduce((a,r)=>a+(r[key]||0),0);
const summary={
  attempted:all.length,
  complete:n(all,r=>r.stage==='complete'),
  sheetNamesAndOrder:n(all,r=>r.tabs),
  formulaLocations:n(all,locations),
  sameFormulaText:n(all,r=>locations(r)&&r.text===r.source),
  formulasAtOriginalAddresses:total(all,'present'),
  unchangedFormulaText:total(all,'text'),
  checked:tests.length,
  stableAfterSave:n(tests,r=>locations(r)&&r.stable===r.source),
  stableResults:total(tests,'stable'),
  replacedCaches:total(tests,'altered'),
  recomputedFiles:n(tests,r=>r.stage==='complete'&&r.recomputed===r.source&&r.controlFormulas===r.source),
  recomputed:total(tests,'recomputed')
};
if(source!==output){
  const method='Open each original in offline Chromium, export to XLSX in memory and reopen. Compare sheet names, order, formula coordinates and normalized model input text. Check exact result type and text on structurally eligible cases. Separately overwrite saved formula answers with a marker, import a fresh copy and compare to the first import. No timing.';
  fs.writeFileSync(output,JSON.stringify({...header,method,summary,cases},null,2)+'\n');
}else assert.deepEqual(summary,receipt.summary);
console.log(summary);
