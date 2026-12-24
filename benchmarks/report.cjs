// Validate the raw samples and build a standalone, dependency-free report.
const fs=require('node:fs'),path=require('node:path'),assert=require('node:assert/strict');
const results=require('./results/engines.json'),browser=require('./results/browser.json');
const {stats}=require('./run.cjs');
const verified=require('./results/verified.json');
const retention=require('./results/retention.json');
const {summarize}=require('./real/summary.cjs');
const {loadModel}=require('../khartoum/web/model-node.cjs');
const {engines,workload,repeats,edits}=results;
const wasm=loadModel();
assert.equal(engines.khartoum.wasmSha256,wasm.sha256);
assert.equal(browser.wasmSha256,wasm.sha256);
assert.equal(verified.engines.khartoum.version,wasm.sha256);
assert.equal(verified.browser.wasmSha256,wasm.sha256);
assert.deepEqual(verified.summary,summarize(verified));
for(const field of ['appSha256','wasmSha256','sha256','chromium'])assert.equal(retention[field],verified.browser[field]);
assert.equal(retention.summary.attempted,verified.cases.length);
for(const name of ['calc','hyperformula'])assert.equal(verified.engines[name].version,engines[name].version);
assert.equal(engines.khartoum.functions,wasm.supportedFunctions(wasm.engine).size);
const labels={khartoum:'Khartoum',calc:'LibreOffice Calc',hyperformula:'HyperFormula'};
const events={load:'Load and first total',edit:'Edit one row',fanout:'Change the shared rate'};
for(const k of Object.keys(labels)){
  for(const {id} of workload)for(const event of Object.keys(events)){
    const v=engines[k].samples[id][event];
    assert.equal(v.length,event==='load'?repeats:repeats*edits);
    assert.deepEqual(engines[k].summary[id][event],stats(v));
  }
}
for(const r of browser.results){
  assert.equal(r.finalTotal,r.rows*(r.rows+1)+14);
  for(const [k,v] of Object.entries(r.samples))assert.deepEqual(r.summary[k],stats(v));
}
const summary=Object.fromEntries(Object.keys(labels).map(k=>[k,engines[k].summary]));
const examples={
  '35742':'Horse show scoring','50916':'School timetable','47766':'Annual bonuses',
  '46121':'Spending by month','48643':'Compound savings','48921':'Trim numeric codes',
  '15671':'Convert numbers to text'
};
const cases=verified.cases.filter(c=>c.times).map(c=>({
  id:c.id,formulas:c.formulas,cells:c.cells,sheets:c.sheets,changed:c.checks.changed,name:examples[c.id],
  times:Object.fromEntries(Object.entries(c.times).map(([name,entry])=>[
    name,Object.fromEntries(Object.entries(entry).map(([op,samples])=>[op,stats(samples)]))
  ]))
})).sort((a,b)=>Number(!!b.name)-Number(!!a.name)||b.formulas-a.formulas);
const imports=verified.cases.map(c=>({
  id:c.id,name:examples[c.id],sheets:c.sheets,formulas:c.formulas,
  status:c.open.status,elapsed:c.open.elapsed,warnings:c.open.warnings,errors:c.open.errorCount,
  imported:c.open.agreed,present:c.open.sourceCount,excluded:c.excluded,
  matched:c.checks&&Object.fromEntries(Object.entries(c.checks.engines).map(([e,val])=>[e,val.matched])),
  timed:!!c.times,save:retention.cases[c.id],differences:c.checks?.overlap.khartoumFunctions
})).sort((a,b)=>a.id.localeCompare(b.id,'en',{numeric:true}));
const options={summary,labels,events,workload,repeats,edits,cases,imports,verified:verified.summary,
  realRepeats:verified.protocol.repeats,retention:retention.summary};
const template=fs.readFileSync(path.join(__dirname,'template.html'),'utf8');
const embed=process.argv[2];
const encoded=p=>fs.readFileSync(p).toString('base64');
const captions=embed&&process.argv[5]
  ? '<track kind="captions" label="English" srclang="en" src="data:text/vtt;base64,'+encoded(process.argv[5])+'">' : '';
function source(file){
  const mime={'.mp4':'video/mp4','.webm':'video/webm'}[path.extname(file)];
  assert(mime,'Use an MP4 or WebM file');
  return '<source type="'+mime+'" src="data:'+mime+';base64,'+encoded(file)+'">';
}
const video=embed?'<video controls playsinline preload="metadata" aria-label="Khartoum benchmark film" poster="data:image/jpeg;base64,'+
  encoded(process.argv[3])+'">'+[embed,process.argv[6]].filter(Boolean).map(source).join('')+captions+'</video>':'';
const dest=embed?process.argv[4]:path.join(__dirname,'report.html');
const html=template.replace('<!--FILM-->',()=>video).replace('/*DATA*/',()=>JSON.stringify(options).replaceAll('<','\\u003c'));
fs.writeFileSync(dest,html);
console.log('Verified all sample summaries. Wrote '+path.basename(dest));
