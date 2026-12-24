// Rebuild every headline from the public per-case receipts. No private XLSX
// data or local Office installation is needed to audit a published report.
'use strict';
const assert=require('node:assert/strict');
const {stats}=require('../run.cjs');
const engines=['khartoum','calc','hyperformula'];
const sum=(xs,fn)=>xs.reduce((total,x)=>total+fn(x),0);
const count=(xs,fn)=>xs.reduce((o,x)=>{const k=fn(x);o[k]=(o[k]||0)+1;return o},{});
const describe=xs=>({files:xs.length,formulas:sum(xs,x=>x.formulas),cells:sum(xs,x=>x.cells),
  sheets:sum(xs,x=>x.sheets),medianFormulas:stats(xs.map(x=>x.formulas)).median});

// Stratification is descriptive. Keep the global inclusion decision, then
// split by the number of formulas in the source, never by an engine time.
function comparison(screened){
  const retained=screened.filter(x=>!x.checks.load),edited=retained.filter(x=>!x.checks.edit);
  const coverage={},times={},fastest={};
  for(const e of engines){
    const item=x=>x.checks.engines[e];
    coverage[e]={
      inputs:screened.filter(x=>item(x).live).length,
      files:screened.filter(x=>item(x).live&&item(x).matched===x.formulas).length,
      formulas:sum(screened,x=>item(x).matched),
      failed:screened.filter(x=>item(x).failed).length
    };
  }
  for(const [op,rows] of [['load',retained],['edit',edited]]){
    const records=rows.map(r=>engines.map(e=>stats(r.times[e][op]).median));
    const low=records.map(r=>Math.min(...r));
    fastest[op]={};
    times[op]={};
    for(const [i,key] of engines.entries()){
      const medians=records.map(r=>r[i]);
      times[op][key]={...stats(medians),sumOfMedians:sum(medians,x=>x)};
      fastest[op][key]=medians.filter((v,j)=>v===low[j]).length;
    }
  }
  return {screened:describe(screened),coverage,load:describe(retained),
    edit:{...describe(edited),changed:sum(edited,x=>x.checks.changed)},times,fastest};
}

function summarize(receipt){
  const {cases,protocol:{repeats}}=receipt;
  assert.equal(cases.length,400);
  assert.equal(new Set(cases.map(c=>c.id)).size,cases.length);
  const screened=cases.filter(x=>!x.excluded);
  const retained=screened.filter(x=>!x.checks.load);
  const opened=cases.filter(x=>x.open.status==='opened');
  const verified=screened.filter(x=>x.open.status==='opened');
  const overlap={counts:{},sharedOther:0};
  for(const row of cases){
    assert.match(row.sha256,/^[a-f\d]{64}$/);
    assert.match(row.id,/^[\w-]+$/);
    assert.equal(!!row.checks,!row.excluded);
    if(row.open.status==='opened'){
      assert.equal(row.open.tabs,row.sheets);
      assert(row.open.parse>=0&&row.open.elapsed>=row.open.parse);
      if(row.checks)assert(Number.isSafeInteger(row.open.agreed)&&row.open.agreed>=0&&row.open.agreed<=row.formulas);
    }
    if(row.excluded){assert(!row.times);continue}
    assert.equal(row.cached,row.formulas);
    assert(row.formulas>0);
    const {counts,sharedOther}=row.checks.overlap;
    assert(Number.isInteger(sharedOther)&&sharedOther>=0&&sharedOther<=(counts.none||0));
    overlap.sharedOther+=sharedOther;
    const entries=Object.entries(counts);
    assert.equal(sum(entries,([,n])=>n),row.formulas);
    for(const [key,n] of entries){
      assert(key==='none'||key===engines.filter(e=>key.split('+').includes(e)).join('+'));
      assert(Number.isInteger(n)&&n>0);
      overlap.counts[key]=(overlap.counts[key]||0)+n;
    }
    for(const key of engines){
      const a=row.checks.engines[key];
      assert.equal(sum(entries,([members,n])=>members.split('+').includes(key)?n:0),a.matched);
      assert(Number.isSafeInteger(a.matched)&&a.matched>=0&&a.matched<=row.formulas);
      if(!row.checks.load)assert(a.live&&!a.failed&&a.matched===row.formulas);
    }
    assert.equal(!!row.times,!row.checks.load);
    if(row.checks.load)continue;
    assert.equal(!!row.checks.changed,!row.checks.edit);
    if(row.checks.changed)assert(row.numericEdit&&row.checks.changed<=row.formulas);
    for(const key of engines){
      assert.equal(!!row.times[key].edit,!row.checks.edit);
      for(const a of Object.values(row.times[key])){
        assert.equal(a.length,repeats);
        assert(a.every(v=>Number.isFinite(v)&&v>0));
      }
    }
  }
  return {
    corpus:describe(cases),overlap,
    structural:count(cases,x=>x.excluded||'included'),
    ...comparison(screened),
    groups:{
      small:{label:'1–9 formulas',...comparison(screened.filter(x=>x.formulas<10))},
      medium:{label:'10–99 formulas',...comparison(screened.filter(x=>x.formulas>=10&&x.formulas<100))},
      large:{label:'100+ formulas',...comparison(screened.filter(x=>x.formulas>=100))}
    },
    numericCandidates:screened.filter(c=>c.numericEdit).length,
    loadChecks:count(screened,x=>x.checks.load||'included'),
    editChecks:count(retained,x=>x.checks.edit||'included'),
    opened:{
      ...describe(opened),
      outcomes:count(cases,x=>x.open.status),
      parse:stats(opened.map(x=>x.open.parse)),
      elapsed:stats(opened.map(x=>x.open.elapsed)),
      withWarnings:opened.filter(x=>x.open.warnings).length,
      withFormulaErrors:opened.filter(x=>x.open.errorCount).length,
      formulaCountPreserved:opened.filter(x=>x.open.sourceCount===x.formulas).length,
      checked:verified.length,
      matchedFiles:verified.filter(x=>x.open.agreed===x.formulas&&x.open.sourceCount===x.formulas).length,
      matchedFormulas:sum(verified,x=>x.open.agreed)
    }
  };
}
module.exports={engines,summarize};
