// No spreadsheet sources, original values or addresses belong in the
// aggregate. The local log is additionally checked against the exact
// pair order, adapter and agent build when generating a fresh receipt.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {resolve} from 'node:path';
import recorded from './recorded.cjs';
import {indexDigest} from './corpus-score.mjs';
import {targetTotals,validateTargetTotals} from './change-target.mjs';
import {mapTotals,validateMapTotals} from './change-map.mjs';
import {counts} from './change-proof.mjs';
import {kinds,loadCases,selectedHash} from './change-cases.mjs';
import {statuses,tools,inputs,timeoutMs,clock,root,results,options} from './change-replay.mjs';
const {sha,installed}=recorded;
const receipt=fileURLToPath(new URL('../results/changes.json',import.meta.url));
const source=fileURLToPath(import.meta.url);
const expected={all:[1910,405,1772],input:[462,178,524],answer:[1134,394,1173],edit:[314,114,628]};
const sum=values=>values.reduce((s,n)=>s+n,0);
const more=['dates','times','calendarBoth','added','removed','replacementBoth'];
const fields=['verified',...more,'changed','revised','matched','exact','unavailable','both','bothChanged','bothExact',
  'calculations','combinations','orders','cells','formulas'];
const count=x=>Number.isSafeInteger(x)&&x>=0;
function aggregate(pairs,rows){
  assert.equal(rows.length,pairs.length);
  const out={pairs:rows.length,families:new Set(pairs.map(p=>p.family)).size,
    files:new Set(pairs.flatMap(p=>[p.a,p.b])).size,explainedFamilies:0,statuses:{},byInputs:counts.map(()=>0)};
  out.target=Object.fromEntries(targetTotals.map(k=>[k,0]));
  out.map=Object.fromEntries(mapTotals.map(k=>[k,0]));
  const families=new Set();
  for(const key of fields)out[key]=0;
  for(const [i,r] of rows.entries()){
    const {status}=r;
    assert(statuses.includes(status));
    out.statuses[status]=(out.statuses[status]??0)+1;
    if(r.target!==null){
      assert(status==='verified'&&r.target?.attempted===1);
      validateTargetTotals(r.target,r.changed,Number(r.matched===2),r.revised);
      for(const k of targetTotals)out.target[k]+=r.target[k];
    }
    if(r.map!==null){
      assert(status!=='open'&&r.map?.windows===1);
      validateMapTotals(r.map,1,Number(status==='verified'),r.changed||0);
      for(const k of mapTotals)out.map[k]+=r.map[k];
    }
    if(status!=='verified')continue;
    for(const k of [...more,'changed','revised','combinations','orders','calculations','matched','exact','unavailable','cells','formulas']){
      assert(count(r[k]));out[k]+=r[k];
    }
    assert(count(r.inputs)&&r.inputs<=5&&r.revised<=Math.min(1,r.inputs)&&r.changed<=Math.min(1,r.inputs));
    assert(r.formulas>=1&&r.formulas<=r.cells&&r.cells<=4096);
    assert(r.exact<=r.matched&&r.matched<=2&&r.unavailable<=2);
    assert(r.combinations===2**r.inputs&&r.orders===counts[r.inputs]&&r.calculations===r.combinations*2);
    assert(r.dates+r.times<=1&&r.added+r.removed<=r.revised);
    assert.equal(r.calendarBoth,r.matched===2?r.dates+r.times:0);
    assert.equal(r.replacementBoth,r.matched===2?r.added+r.removed:0);
    out.verified++;
    out.both+=Number(r.matched===2);
    out.bothChanged+=Number(r.matched===2&&r.changed===1);
    out.bothExact+=Number(r.exact===2);
    out.byInputs[r.inputs]++;
    families.add(pairs[i].family);
  }
  out.explainedFamilies=families.size;
  return out;
}
function validateSummary(part,kind){
  const t=part;
  assert.deepEqual([t.pairs,t.families,t.files],expected[kind]);
  assert(Object.entries(t.statuses).every(([name,n])=>statuses.includes(name)&&count(n)));
  assert.equal(sum(Object.values(t.statuses)),t.pairs);
  for(const fail of ['worker','timeout','invalid','failure'])assert(!t.statuses[fail]);
  for(const key of [...fields,'explainedFamilies'])assert(count(t[key]));
  assert(t.explainedFamilies<=Math.min(t.families,t.verified));
  assert(t.byInputs.length===counts.length&&t.byInputs.every(count));
  assert.equal(sum(t.byInputs),t.verified);
  assert.equal(t.statuses.verified??0,t.verified);
  assert.equal(t.calculations,t.combinations*2);
  assert.equal(t.combinations,sum(t.byInputs.map((n,j)=>n*2**j)));
  assert.equal(t.orders,sum(t.byInputs.map((n,j)=>n*counts[j])));
  assert(t.formulas>=t.verified&&t.formulas<=t.cells&&t.cells<=t.verified*4096);
  assert(t.exact<=t.matched&&t.matched<=2*t.verified&&t.unavailable<=2*t.verified);
  assert(t.changed<=t.verified-t.byInputs[0]&&t.revised<=t.verified-t.byInputs[0]);
  assert(t.bothExact<=t.both&&t.both<=t.verified&&t.bothChanged<=Math.min(t.changed,t.both));
  assert(t.bothChanged>=t.both+t.changed-t.verified);
  assert(t.added+t.removed<=t.revised&&t.dates+t.times<=t.verified);
  for(const [n,b] of [[t.added+t.removed,t.replacementBoth],[t.dates+t.times,t.calendarBoth]]){
    assert(b<=Math.min(n,t.both)&&b>=n+t.both-t.verified);
  }
  assert(t.both*2<=t.matched&&t.matched<=t.verified+t.both);
  validateTargetTotals(t.target,t.changed,t.bothChanged,t.revised);
  validateMapTotals(t.map,t.pairs,t.verified,t.changed);
  assert(t.map.windows<=t.pairs-(t.statuses.open||0));
  assert(t.bothExact*2<=t.exact&&t.exact<=t.verified+t.bothExact);
}
function verify(report,build){
  const {header,all,byKind}=report;
  assert.deepEqual(report.build,build);
  assert.deepEqual(header.tools,tools());
  assert.equal(header.wasm,build.wasmSha256);assert.equal(header.clock,clock);
  assert.deepEqual(header.options,options);
  assert.equal(header.timeoutMs,timeoutMs);assert.equal(header.selection,selectedHash);
  assert.equal(header.index,indexDigest);
  assert.equal(report.scorer,sha(readFileSync(source)));
  assert(/^[\da-f]{64}$/.test(report.rawSha256)&&/^[\da-f]{64}$/.test(header.reader));
  assert.deepEqual(Object.keys(byKind),kinds);
  for(const [name,record] of Object.entries({all,...byKind}))validateSummary(record,name);
  for(const field of ['pairs',...fields])assert.equal(sum(kinds.map(k=>byKind[k][field])),all[field]);
  for(const k of targetTotals)assert.equal(sum(kinds.map(kind=>byKind[kind].target[k])),all.target[k]);
  for(const k of mapTotals)assert.equal(sum(kinds.map(kind=>byKind[kind].map[k])),all.map[k]);
  for(const name of statuses)assert.equal(sum(kinds.map(k=>byKind[k].statuses[name]??0)),all.statuses[name]??0);
  for(const [i,n] of all.byInputs.entries())assert.equal(sum(kinds.map(k=>byKind[k].byInputs[i])),n);
  return report;
}
function compile(build){
  const {pairs,index}=loadCases(root);
  const raw=readFileSync(results,'utf8');
  const [header,...rows]=raw.trim().split('\n').map(line=>JSON.parse(line));
  assert.deepEqual(header,inputs(),'Inconsistent reader, dataset or runtime');
  assert.equal(rows.length,pairs.length,'Incomplete comparison replay');
  for(const [i,row] of rows.entries())assert.equal(row.index,i,'Missing or duplicated pair');
  const byKind={};
  for(const kind of kinds){
    byKind[kind]=aggregate(pairs.filter(p=>p.kind===kind),rows.filter((_,i)=>pairs[i].kind===kind));
  }
  return verify({createdAt:new Date().toISOString(),archive:index.source,manifest:index.list,build,header,
    scorer:sha(readFileSync(source)),rawSha256:sha(raw),all:aggregate(pairs,rows),byKind},build);
}
if(process.argv[1]&&import.meta.url===pathToFileURL(resolve(process.argv[1])).href){
  const flag=process.argv[2];
  assert(process.argv.length===3&&['--write','--check'].includes(flag));
  const build=installed(),r=flag==='--write'?compile(build):verify(JSON.parse(readFileSync(receipt)),build);
  if(flag==='--write')writeFileSync(receipt,JSON.stringify(r,null,2)+'\n');
  const a=r.all;
  console.log('Related files',a.verified+'/'+a.pairs,'pairs recalculated,',a.bothChanged,'changes with both caches matched,',
    a.revised,'with a revised formula,',a.orders,'orders checked.');
  console.log('Targets',a.target.proposed+'/'+a.target.attempted,'checked proposals,',a.target.single,'with a single edit.');
  console.log('Range maps',a.map.windows+'/'+a.pairs,'available,',a.map.focusNumeric,'changed numeric targets,',
    a.map.explainedChanged,'also explained.');
}
export {aggregate,verify,validateSummary};
