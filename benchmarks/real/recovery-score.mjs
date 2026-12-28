// Never publish the source archive, selection coordinates, altered copies,
// raw output of the reader or individual receipts. Keep the full denominator.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {fileURLToPath,pathToFileURL} from 'node:url';
import recorded from './recorded.cjs';
import {indexDigest} from './corpus-score.mjs';
import {results,inputs,timeoutMs,options,clock,tools,grant,selection} from './recovery-replay.mjs';
const {sha,installed}=recorded;
const receipt=fileURLToPath(new URL('../results/recovery.json',import.meta.url)),source=fileURLToPath(import.meta.url);
const fields=['clean','originalLead','originalErrors','originalDifferences','alteredErrors','alteredDifferences',
  'limited','silent','offered','found','first','tested','incomplete','ambiguous','unresolved','refused','exact',
  'wrong','checks','control','controlRefused','controlProposal','calendar','chain','calendarExact','chainExact','silentExact'];
const strata=['clean','existing'];
const hash=v=>typeof v==='string'&&/^[\da-f]{64}$/.test(v);
const keys=(obj,list)=>assert.deepEqual(Object.keys(obj).sort(),[...list].sort());
function validateCounts(b,n){
  assert(Number.isSafeInteger(n)&&n>=0);
  for(const k of fields)assert(Number.isSafeInteger(b[k])&&b[k]>=0&&(k==='checks'||b[k]<=n),k);
  assert(b.clean+b.originalDifferences<=n&&b.clean+b.originalErrors<=n);
  assert(b.originalLead<=b.originalDifferences);
  assert(b.silent<=b.alteredDifferences&&b.silent+b.alteredErrors<=n&&b.silent+b.alteredErrors>=b.alteredDifferences);
  assert(b.offered<=b.alteredDifferences&&b.found<=b.offered&&b.first<=b.found);
  assert.equal(b.tested+b.refused,b.offered);
  assert.equal(b.control+b.controlRefused,b.offered);
  assert(b.controlProposal<=b.control);
  assert.equal(b.exact+b.wrong+b.incomplete+b.ambiguous+b.unresolved,b.tested);
  assert(b.exact<=b.first);
  for(const k of ['chain','calendar','silent']){
    const base=k==='silent'?n:b.offered;
    assert(b[k]<=base&&b[k+'Exact']<=Math.min(b[k],b.exact));
    assert(b[k+'Exact']>=b[k]+b.exact-base);
  }
  const proposed=b.exact+b.wrong;
  if(proposed)assert(b.checks>=4*proposed);
  else assert.equal(b.checks,0);
}
function aggregate(rows){
  const summary={books:rows.length,...Object.fromEntries(fields.map(k=>[k,0]))};
  for(const row of rows){
    keys(row,['index',...fields]);validateCounts(row,1);
    for(const key of fields)summary[key]+=row[key];
  }
  validateCounts(summary,summary.books);
  return summary;
}
function verify(report,build){
  keys(report,['createdAt','header','scorer','rawSha256','all',...strata]);
  const {header,all,clean,existing}=report;
  keys(header,[...Object.keys(build),'reader','clock','timeoutMs','options','grant','index','selection','tools','node']);
  assert(Number.isFinite(Date.parse(report.createdAt))&&hash(report.rawSha256)&&hash(header.reader));
  assert(/^v\d+\.\d+\.\d+$/.test(header.node));
  assert.deepEqual(header,{...build,reader:header.reader,clock,timeoutMs,options,grant,index:indexDigest,selection,tools:tools(),node:header.node});
  assert.equal(report.scorer,sha(readFileSync(source)));
  assert.equal(all.books,146);
  for(const part of [all,clean,existing]){keys(part,['books',...fields]);validateCounts(part,part.books)}
  for(const key of ['books',...fields])assert.equal(clean[key]+existing[key],all[key]);
  assert.equal(clean.books,all.clean);assert.equal(existing.clean,0);
  return report;
}
function compile(){
  const raw=readFileSync(results,'utf8');
  const [header,...rows]=raw.trimEnd().split('\n').map(line=>JSON.parse(line));
  assert.deepEqual(header,inputs(),'Re-run with the installed reader and the pinned intervention.');
  rows.forEach((row,i)=>assert.equal(row.index,i));
  return {createdAt:new Date().toISOString(),header,scorer:sha(readFileSync(source)),rawSha256:sha(raw),
    all:aggregate(rows),clean:aggregate(rows.filter(r=>r.clean)),existing:aggregate(rows.filter(r=>!r.clean))};
}
if(process.argv[1]&&import.meta.url===pathToFileURL(process.argv[1]).href){
  const flag=process.argv[2];assert(process.argv.length===3&&['--check','--write'].includes(flag));
  const report=verify(flag==='--write'?compile():JSON.parse(readFileSync(receipt)),installed());
  if(flag==='--write')writeFileSync(receipt,JSON.stringify(report,null,2)+'\n');
  const a=report.all;
  console.log('Shared inputs',a.first+'/'+a.books,'found first,',a.exact,'restored the original number,',
    a.wrong,'different proposals,',a.controlProposal+'/'+a.control,'proposals without the right answer.');
}
export {fields,aggregate,verify,validateCounts};
