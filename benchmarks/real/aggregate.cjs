'use strict';
const os=require('node:os');
const {createHash}=require('node:crypto');
const {qualify}=require('./qualify.cjs');
const {read,fs,path,manifest,assert,data,runtime,same}=require('./common.cjs');
const {engines,summarize}=require('./summary.cjs');
const plan=read('plan');
assert.deepEqual(plan,qualify(),'Screening decision changed');
// Describe disagreements only after freezing the sample. Keep user data,
// unknown function names, literal strings and formula text out of the report.
const outputs=engines.map(e=>read('validation/'+e).cases);
const known=runtime.supportedFunctions(runtime.engine);
function overlap(id){
  const {tabs,expected}=data(id);
  const counts={},names=new Set();
  const maps=tabs.map(t=>new Map(t.cells.filter(c=>c[2]==='f').map(([r,c,,v])=>[r+','+c,v])));
  let sharedOther=0;
  for(const [j,[tab,row,col,goal]] of expected.entries()){
    const values=outputs.map(v=>v[id].before?.[j]);
    const equal=engines.filter((_,i)=>same(values[i],goal));
    const key=equal.join('+')||'none';
    counts[key]=(counts[key]||0)+1;
    if(!equal.length&&values.every((v,i)=>v!==undefined&&values.slice(i+1).every(w=>same(v,w))))sharedOther++;
    if(!equal.includes('khartoum')){
      const raw=maps[tab].get(row+','+col);
      const expression=raw.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'/g,'').toUpperCase();
      for(const name of expression.match(/[A-Z0-9_.]+(?=\s*\()/g)||[]){
        const fn=name.replace(/^(?:_XLFN\.|_XLWS\.)+/,'');
        if(known.has(fn))names.add(fn);
      }
    }
  }
  return {counts,sharedOther,khartoumFunctions:[...names].sort()};
}
const timings=Object.fromEntries(engines.map(e=>[e,read('combined-'+e)]));
for(const e of engines){
  const result=timings[e];
  assert.equal(result.sha256,manifest.sha256);
  assert.equal(result.version,plan.versions[e]);
  assert.deepEqual(Object.keys(result.cases),Object.keys(plan.cases));
}
const {cases:ui,...browser}=read('opened');
assert.equal(browser.wasmSha256,runtime.sha256);
assert.equal(browser.sha256,manifest.sha256);
const app=fs.readFileSync(path.resolve(__dirname,'../../khartoum/Khartoum.html'));
assert.equal(createHash('sha256').update(app).digest('hex'),browser.appSha256);
assert.equal(Object.keys(ui).length,manifest.items.length);
const results={
  name:'Khartoum · SpreadsheetBench Verified workbook replay',
  dataset:{source:manifest.source,sha256:manifest.sha256,selection:'First golden workbook per task',
    attribution:'SpreadsheetBench, Zeyao Ma et al. (2024), Verified 400 with Shortcut.ai (2025)',
    license:'https://creativecommons.org/licenses/by-sa/4.0/',
    paper:'https://arxiv.org/abs/2406.14991'},
  protocol:{unit:'ms',warmups:plan.warmups*3,repeats:plan.repeats*3,
    agreement:'Typed saved results. Numeric tolerance 1e-9 × max(1, |a|, |b|).',
    timing:'All cells into empty named tabs through first result read. Change one numeric input by 1 through first changed result read.',
    aggregation:'Median and nearest-rank p95 across per-workbook medians. Equal weight per workbook.',
    edits:'A changed result, three-engine agreement and a successful reset are required. No independent edited oracle.',
    browser:'One XLSX decode, calculate and synchronous layout per file, fresh offline page. Opens do not certify correctness.',
    scope:'An adaptation for calculation engines. This is not a SpreadsheetBench task-completion score.'},
  system:{cpu:os.cpus()[0].model,platform:os.platform(),release:os.release(),
    arch:os.arch(),parallelism:os.availableParallelism(),node:process.version},
  engines:Object.fromEntries(engines.map(e=>[e,{version:timings[e].version,sessions:timings[e].sessions}])),
  browser
};
const cases=manifest.items.map(({operators,...m})=>{
  const c={...m},id=c.id;
  // Allow-list counts and statuses, never text, formulae, tab names or data.
  const {status,parse,elapsed,tabs,warnings,errorCount,sourceCount,agreed}=ui[id];
  c.open={status,parse,elapsed,tabs,warnings,errorCount,sourceCount,agreed};
  if(!m.excluded){
    c.checks={...plan.screen[id],overlap:overlap(id)};
    if(m.numericEdit){
      const [tab,row,col]=data(id).edit;
      c.editPosition={tab:tab+1,row,col};
    }
    if(plan.cases[id]){
      c.times=Object.fromEntries(engines.map(e=>[e,timings[e].cases[id]]));
    }
  }
  return c;
});
const summary=summarize({...results,cases});
const dest=path.resolve(__dirname,'../results/verified.json');
fs.writeFileSync(dest,JSON.stringify({...results,summary,cases},null,2)+'\n');
console.log(JSON.stringify(summary,null,2));
