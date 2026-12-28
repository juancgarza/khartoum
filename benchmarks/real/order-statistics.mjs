// Repeated SMALL(IF(...,ROW(...))) in six related SpreadsheetBench files.
// Load the XLSX and warm up the browser outside the timed section. Never
// include worksheet values, sheet names or original filenames in output.
import {readFileSync} from 'node:fs';
import {resolve,join} from 'node:path';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {createHash} from 'node:crypto';
import assert from 'node:assert/strict';
import {indexDigest} from './corpus-score.mjs';
import {startBrowser} from './grid-engine.mjs';

const here=fileURLToPath(new URL('.',import.meta.url));
const root=resolve(process.env.KH_CORPUS||join(here,'../.out/corpus'));
const apps=[resolve(process.env.KH_TEST_HTML||join(here,'../../khartoum/Khartoum.html'))];
const args=process.argv.slice(2);
if(args.length){
  assert(args.length===2&&args[0]==='--compare-app','Expected --compare-app PATH_TO_TRUSTED_BASELINE_HTML');
  apps.unshift(resolve(args[1]));
}
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const read=(path,expected)=>{
  const bytes=readFileSync(path);
  assert.equal(sha(bytes),expected,'Fixture digest mismatch');
  return bytes;
};
const builds=apps.map(path=>sha(readFileSync(path)));
assert.equal(new Set(builds).size,builds.length,'Expected different builds');
const index=JSON.parse(read(join(root,'index.json'),indexDigest));
const samples=index.files.filter(r=>r.tabs===2&&r.stored===628);
assert.equal(samples.length,6);
const sessions=[];
const sortKeys=([a],[b])=>a-b;
const median=series=>[...series].sort((a,b)=>a-b)[Math.floor(series.length/2)];

function load(encoded){
  book=readWorkbookData(fromBase64(encoded),'xlsx','Sample');
  values=[];
  delete book.pendingResults;
  for(const s of book.sheets)delete s.iterationSeeds;
}

function calculate(reference){
  const t=performance.now();
  model=freshModel(null,46383.25);
  const ms=performance.now()-t;
  const tabs=reference.names.map(name=>book.sheets.findIndex(s=>s.name===name));
  const results=model.results.map(tab=>[...tab.cells].map(([k,v])=>[k,v.type,v.text]));
  const edges=[...model.dependencies.reads];
  let matched=0,orders=0;
  for(const [tab,key,type,expected] of reference.cells){
    const i=tabs[tab],formula=model.inputs[i]?.get(key);
    if(!formula?.startsWith('='))continue;
    if(/\bSMALL\s*\(\s*IF\s*\(/i.test(formula)&&/\bROW\s*\(/i.test(formula))orders++;
    if(sameExcelResult(type,expected,model.results[i].cells.get(key)))matched++;
  }
  return {ms,matched,orders,results,edges};
}

// Pick the literal read directly by the most formulas. Exercise the same
// incremental update or full fallback as editing one cell in the worksheet.
function edit(){
  const candidates=[];
  for(const [id,owners] of model.dependencies.singles){
    const i=Math.floor(id/tabStride),k=id%tabStride;
    const old=model.inputs[i].get(k);
    if(old&&!/^[=+@]/.test(old))candidates.push({i,k,old,reads:owners.length,id});
  }
  const {i,k,old,reads}=candidates.sort((a,b)=>b.reads-a.reads||a.id-b.id)[0];
  const x=k%maxCols,y=Math.floor(k/maxCols),after="'__no_matching_rows__";
  const before=model.results.map(t=>new Map([...t.cells].map(([key,v])=>[key,v.text])));
  book.sheets[i].rows[y][x]=after;
  model.setUserInput(i,y+1,x+1,after);
  model.evaluateEdits(i,[[x,y,old,after]]);
  const changed=model.results.reduce((n,t,tab)=>n+[...t.cells].filter(([key,v])=>
    model.inputs[tab].get(key)?.startsWith('=')&&v.text!==before[tab].get(key)).length,0);
  return {reads,changed,verified:sameAgentResults(model,freshModel(null,46383.25))};
}
try{
  for(const [i,app] of apps.entries()){
    const b=await startBrowser(app);
    sessions.push(b);
    assert.equal(b.page.url(),pathToFileURL(app).href);
    assert.equal(b.browser.version(),sessions[0].browser.version());
    assert.equal(sha(readFileSync(app)),builds[i]);
  }
  console.log(JSON.stringify({builds,chromium:sessions[0].browser.version(),trials:5,unit:'ms'}));
  let checked=0,total=0;
  for(const [file,sample] of samples.entries()){
    const path=join(root,'files',sample.key);
    const encoded=read(path+'.bin',sample.key).toString('base64');
    const reference=JSON.parse(read(path+'.json',sample.answers));
    assert.equal(reference.cells.length,sample.references);
    const timings=sessions.map(()=>[]);
    let expected,orders;
    for(const {page} of sessions)await page.evaluate(load,encoded);
    for(let run=-1;run<5;run++){
      const order=sessions.map((_,i)=>i);
      if((run+file)%2)order.reverse();
      for(const idx of order){
        const outcome=await sessions[idx].page.evaluate(calculate,reference);
        assert.equal(outcome.matched,sample.references);
        assert.equal(outcome.orders,sample.references-2);
        orders=outcome.orders;
        assert.equal(outcome.edges.length,sample.references);
        const signature=sha(JSON.stringify([outcome.results.map(tab=>tab.sort(sortKeys)),outcome.edges.sort(sortKeys)]));
        expected??=signature;
        assert.equal(signature,expected,'Typed results or per-cell reads changed');
        if(run>=0)timings[idx].push(outcome.ms);
      }
    }
    let change;
    for(const {page,errors} of sessions){
      const result=await page.evaluate(edit);
      assert(result.verified&&result.changed>0&&result.reads>=orders);
      change??=result;
      assert.deepEqual(result,change);
      assert(!errors.length,'Browser error or external request');
    }
    console.log(JSON.stringify({file:file+1,checked:sample.references,orders,change,
      medianMs:timings.map(t=>Number(median(t).toFixed(1)))}));
    checked+=sample.references;total+=orders;
  }
  console.log(samples.length,'workbooks,',checked,'saved formula results,',total,'ordered selections');
}finally{
  for(const b of sessions)await b.browser.close();
}
