// Join three independent processes in chronological order. Preserve all
// observations, including slow trials. The first session used run.cjs's
// default engine order before it exposed that order in the output.
'use strict';
const {stats}=require('../run.cjs');
const {read,write,fs,path,assert,runtime}=require('./common.cjs');
const {engines}=require('./summary.cjs');
const rounds=[1,2,3];
const load=name=>rounds.map(n=>read('../round-'+n+'/'+name));
const save=(name,obj)=>fs.writeFileSync(path.resolve(__dirname,'../results',name+'.json'),JSON.stringify(obj,null,2)+'\n');
function combine(base,keys,entries,check){
  for(const key of keys){
    const series=entries.map(r=>r.samples[key]);
    assert(series.every(a=>a.length===series[0].length&&a.every(v=>Number.isFinite(v)&&v>0)));
    for(const [i,a] of series.entries())assert.deepEqual(stats(a),entries[i].summary[key]);
    base.samples[key]=series.flat();
    base.summary[key]=stats(base.samples[key]);
    assert.equal(base.summary[key].n,check(key));
  }
}

const suite=load('engines'),synthetic=structuredClone(suite[0]);
synthetic.sessions=suite.map(x=>({measuredAt:x.measuredAt,repeats:x.repeats,warmups:x.warmups,
  order:x.order||['khartoum','hyperformula','calc']}));
delete synthetic.order;
synthetic.repeats*=rounds.length;
synthetic.warmups*=rounds.length;
for(const r of suite){
  assert.equal(r.engines.khartoum.wasmSha256,runtime.sha256);
  assert.deepEqual(r.system,synthetic.system);
  assert.deepEqual(r.workload,synthetic.workload);
  assert.equal(r.edits,synthetic.edits);
  assert.equal(r.repeats,9);
  assert.equal(r.warmups,1);
}
for(const [i,e] of engines.entries()){
  assert.deepEqual(synthetic.sessions.map(s=>s.order[i]).sort(),[...engines].sort());
  for(const {id} of synthetic.workload){
    const refs=suite.map(s=>{
      const item=s.engines[e];
      assert.equal(item.version,synthetic.engines[e].version);
      return {samples:item.samples[id],summary:item.summary[id]};
    });
    const obj=synthetic.engines[e];
    combine({samples:obj.samples[id],summary:obj.summary[id]},['load','edit','fanout'],refs,
      key=>synthetic.repeats*(key==='load'?1:synthetic.edits));
  }
}
const windows=load('browser'),browser=structuredClone(windows[0]);
browser.sessions=windows.map(x=>({measuredAt:x.measuredAt,repeats:x.repeats,warmups:x.warmups}));
browser.repeats*=rounds.length;
browser.warmups*=rounds.length;
for(const b of windows){
  assert.equal(b.wasmSha256,runtime.sha256);
  assert.equal(b.chromium,browser.chromium);
  assert.deepEqual(b.viewport,browser.viewport);
  assert.equal(b.repeats,7);
  assert.equal(b.warmups,1);
}
for(const [i,target] of browser.results.entries()){
  const items=windows.map(b=>b.results[i]);
  for(const col of ['rows','filled','domCells','finalTotal'])assert(items.every(s=>s[col]===target[col]));
  combine(target,['load','edit','spill'],items,key=>browser.repeats*(key==='edit'?7:1));
}
const paired=Object.fromEntries(engines.map(e=>[e,load('timed-'+e)]));
const schedule=rounds.map((_,i)=>[...engines].sort((a,b)=>
  Date.parse(paired[a][i].timestamp)-Date.parse(paired[b][i].timestamp)));
for(const [i,e] of engines.entries()){
  assert.deepEqual(schedule.map(s=>s[i]).sort(),[...engines].sort());
  const entries=paired[e],out=structuredClone(entries[0]);
  for(const t of entries){
    for(const k of ['sha256','version'])assert.equal(t[k],out[k]);
    assert.deepEqual(Object.keys(t.cases),Object.keys(out.cases));
  }
  out.sessions=entries.map((s,i)=>({timestamp:s.timestamp,order:schedule[i],repeats:9,warmups:1}));
  for(const [id,t] of Object.entries(out.cases)){
    for(const run of entries)assert.deepEqual(Object.keys(t),Object.keys(run.cases[id]));
    for(const op of Object.keys(t)){
      t[op]=entries.flatMap(run=>{
        const a=run.cases[id][op];
        assert.equal(a.length,9);
        assert(a.every(v=>Number.isFinite(v)&&v>0));
        return a;
      });
    }
  }
  write('combined-'+e,out);
}
save('engines',synthetic);
save('browser',browser);
console.log('3 complete sessions, verified engine orders, all observations retained.');
