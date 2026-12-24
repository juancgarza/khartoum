// Validate the raw samples and build a standalone, dependency-free report.
const fs=require('node:fs'),path=require('node:path'),assert=require('node:assert/strict');
const results=require('./results/engines.json'),browser=require('./results/browser.json');
const {stats}=require('./run.cjs');
const {loadModel}=require('../khartoum/web/model-node.cjs');
const {engines,workload,repeats,edits}=results;
const wasm=loadModel();
assert.equal(engines.khartoum.wasmSha256,wasm.sha256);
assert.equal(browser.wasmSha256,wasm.sha256);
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
const options={summary,labels,events,workload,repeats,edits};
const template=fs.readFileSync(path.join(__dirname,'template.html'),'utf8');
const embed=process.argv[2];
const video=embed?'<video controls playsinline preload="metadata" aria-label="Khartoum benchmark film" poster="data:image/jpeg;base64,'+
  fs.readFileSync(process.argv[3]).toString('base64')+'" src="data:video/mp4;base64,'+fs.readFileSync(embed).toString('base64')+'"></video>':'';
const dest=embed?process.argv[4]:path.join(__dirname,'report.html');
const html=template.replace('<!--FILM-->',()=>video).replace('/*DATA*/',()=>JSON.stringify(options).replaceAll('<','\\u003c'));
fs.writeFileSync(dest,html);
console.log('Verified all sample summaries. Wrote '+path.basename(dest));
