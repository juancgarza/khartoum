// Benchmark a reproducible fault in a copy of each selected workbook.
// Do not skip misses or retry a different cell. Worker exceptions, altered
// files, verification failures and timeouts invalidate the run.
import {appendFileSync,readFileSync,writeFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {spawnSync} from 'node:child_process';
import {join,resolve} from 'node:path';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {isMainThread,Worker,workerData,parentPort} from 'node:worker_threads';
import assert from 'node:assert/strict';
import recorded from './recorded.cjs';
import {checked} from './change-cases.mjs';
import {indexDigest} from './corpus-score.mjs';
import {exercise,options,clock,grant} from './recovery-proof.mjs';

const here=fileURLToPath(new URL('.',import.meta.url)),agent=resolve(here,'../../khartoum/agent');
const root=resolve(process.env.KH_CORPUS||join(here,'../.out/corpus'));
const reader=join(agent,'dist/workbook.cjs'),results=join(root,'recovery.jsonl'),timeoutMs=240000;
const {sha,installed}=recorded;
const selection='76f66431d7801dfc5a66d0089d327f5369f702ac876a1d53ab3712ba9f7fcb88';
const tools=()=>Object.fromEntries(['recovery-replay.mjs','recovery-proof.mjs','recovery_cases.py','corpus.py',
  'change-cases.mjs','change-map.mjs','../../khartoum/agent/build.cjs','../../khartoum/agent/package-lock.json',
  '../../khartoum/web/reader-build.cjs'].map(name=>[name,sha(readFileSync(resolve(here,name)))]));
function inputs(){
  const data=readFileSync(reader),build=installed();
  const m=/new WebAssembly\.Module\(Buffer\.from\('([A-Za-z0-9+/=]+)','base64'\)\)/.exec(data.toString());
  assert(m,'Expected an offline workbook reader. Rebuild the agent.');
  assert.equal(sha(Buffer.from(m[1],'base64')),build.wasmSha256);
  return {...build,reader:sha(data),clock,timeoutMs,options,grant,index:indexDigest,selection,tools:tools(),node:process.version};
}
function python(args,input){
  const r=spawnSync('python3',['-B',join(here,'recovery_cases.py'),...args],{
    input,maxBuffer:1024*1024*128,timeout:timeoutMs,env:{...process.env,KH_CORPUS:root}
  });
  assert.equal(r.status,0,'Could not reconstruct the fixed intervention from XML.');
  return r.stdout;
}
function cases(path){
  const manifest=JSON.parse(checked(join(root,'index.json'),indexDigest));
  const inventory=new Map(manifest.files.map(row=>[row.key,row]));
  const list=JSON.parse(path?readFileSync(path):python(['--select',indexDigest]));
  assert.equal(sha(JSON.stringify(list)),selection);
  assert.equal(list.length,146);assert.equal(new Set(list.map(q=>q.key)).size,list.length);
  return list.map(q=>{
    const row=inventory.get(q.key);
    assert(row.hashMatch&&row.references&&!row.macro);
    return {...q,answers:row.answers};
  });
}
function runOne(create,q,index){
  const base=join(root,'files',q.key);
  const bytes=checked(base+'.bin',q.key);
  const truth=JSON.parse(checked(base+'.json',q.answers));
  const raw=python(['--trial'],JSON.stringify(q)),end=raw.indexOf(10);
  assert(end>0&&end<=64);
  const original=Number(raw.subarray(0,end)),copy=raw.subarray(end+1);
  const result=exercise(create,bytes,copy,q,truth,original,index);
  assert.equal(sha(bytes),q.key);
  return result;
}
async function single(q,index,path,diagnostic){
  const worker=new Worker(new URL(import.meta.url),{workerData:{q,index,path,diagnostic}});
  try{
    return await new Promise((resolve,reject)=>{
      const timer=setTimeout(()=>reject(Error('Time limit at case '+index)),timeoutMs);
      const stop=err=>{clearTimeout(timer);reject(err)};
      worker.once('error',()=>stop(Error('Worker failed at case '+index)));
      worker.once('exit',()=>stop(Error('No reply at case '+index)));
      worker.once('message',r=>{
        clearTimeout(timer);
        if(r.failure&&!diagnostic)return reject(Error('Check failed at case '+index));
        resolve(r);
      });
    });
  }finally{await worker.terminate()}
}
async function replay(diagnostic=false){
  const path=diagnostic&&process.env.KH_TEST_READER||reader;
  const header=diagnostic?null:inputs();
  const rows=cases(diagnostic&&process.env.KH_TEST_SELECTION);
  if(!diagnostic)writeFileSync(results,JSON.stringify(header)+'\n');
  const sums={};let failed=0;
  for(const [index,q] of rows.entries()){
    const row=await single(q,index,path,diagnostic);
    if(row.failure)failed++;
    else for(const [k,v] of Object.entries(row))sums[k]=(sums[k]||0)+v;
    const line=JSON.stringify({index,...row});
    if(diagnostic)console.log(line);
    else appendFileSync(results,line+'\n');
    if((index+1)%25===0||index+1===rows.length)console.log('#',index+1,JSON.stringify(sums));
  }
  assert.equal(failed,0);
  if(!diagnostic)assert.deepEqual(inputs(),header,'Build changed during replay');
}
if(!isMainThread&&workerData?.q){
  const {q,index,path,diagnostic}=workerData;
  try{parentPort.postMessage(runOne(createRequire(import.meta.url)(path),q,index))}
  catch(e){
    // Diagnostics may report line numbers in the adapter. Never export
    // private contents, stack traces or raw exception messages.
    const line=diagnostic?/\brecovery-proof\.mjs:(\d+)/.exec(e.stack||'')?.[1]:null;
    parentPort.postMessage({failure:true,...(diagnostic?{line:Number(line||0)}:{})});
  }
}else if(process.argv[1]&&import.meta.url===pathToFileURL(process.argv[1]).href){
  assert(process.argv.length<=3&&[undefined,'--diagnostic'].includes(process.argv[2]));
  await replay(process.argv[2]==='--diagnostic');
}
export {cases,results,inputs,timeoutMs,options,clock,tools,grant,selection,reader};
