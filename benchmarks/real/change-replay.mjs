// One agent, two operator-selected byte arrays and one fixed cell per
// pair. Keep paths, addresses, messages, worksheet data and formulas out
// of the receipts, even on errors.
import {readFileSync,appendFileSync,writeFileSync,existsSync} from 'node:fs';
import {createRequire} from 'node:module';
import {spawnSync} from 'node:child_process';
import {join,resolve} from 'node:path';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {isMainThread,Worker,workerData,parentPort} from 'node:worker_threads';
import assert from 'node:assert/strict';
import recorded from './recorded.cjs';
import {loadCases,selectedHash,checked} from './change-cases.mjs';
import {checkTarget} from './change-target.mjs';
import {windowFor,validateMap} from './change-map.mjs';
import {validateExplanation} from './change-proof.mjs';
import {indexDigest} from './corpus-score.mjs';
const here=fileURLToPath(new URL('.',import.meta.url)),agent=resolve(here,'../../khartoum/agent');
const root=resolve(process.env.KH_CORPUS||join(here,'../.out/corpus'));
const reader=join(agent,'dist/workbook.cjs');
const clock=46383.25,timeoutMs=240000;
const {sha,installed}=recorded;
const digest=path=>sha(readFileSync(path));
const options={includeValues:true,includeFormula:true,includeCalendar:true,includeReplacement:true};
const tools=()=>Object.fromEntries(['change-source.py','change-replay.mjs','change-proof.mjs','change-map.mjs','change-target.mjs','change-cases.mjs','corpus.py',
  '../../khartoum/agent/build.cjs','../../khartoum/agent/package-lock.json','../../khartoum/web/reader-build.cjs']
  .map(name=>[name,digest(resolve(here,name))]));
const base=join(root,'files');
const results=join(root,'changes.jsonl');
const refusal=[
  ['formula',/ordinary scalar formula|arithmetic|additional formula|formula changed|formula was added|more than one formula/i],
  ['layout',/references changed|arrays or spills/i],
  ['numeric',/numeric formula|visible number|valid Excel date/i],
  ['visibility',/accessible|visible worksheet|whole calculation|cannot.*hidden|within this session/i],
  ['type',/logical inputs|same type|editable input|existing number|literal inputs/i],
  ['inputs',/five inputs/i],['trace',/traceable/i],
  ['size',/choose a smaller|smaller pair|smaller workbooks/i],
  ['consistency',/date system|identical inputs|followed a new|Recalculation changed|precision|reconciled/i],
  ['unauthorized',/sheet name|A1 reference|sheet scope/i]
];
const statuses=[...refusal.map(([key])=>key),'other','open','failure','invalid','worker','timeout','verified'];
function endpoint({id,hash,tab,key}){
  const {names,cells}=JSON.parse(checked(join(base,id+'.json'),hash));
  const entry=cells.find(([i,k,t])=>i===tab&&k===key&&t===1);
  assert(entry&&Number.isFinite(Number(entry[3])));
  return {window:windowFor(names[tab],key),value:Number(entry[3]),bytes:checked(join(base,id+'.bin'),id)};
}
function runPair(create,{a,b,from,to,key,firstHash,secondHash}){
  const prior=endpoint({id:a,hash:firstHash,tab:from,key});
  const later=endpoint({id:b,hash:secondHash,tab:to,key});
  const {window}=later;
  assert.equal(prior.window.address.toLowerCase(),window.address.toLowerCase());
  const {openWorkbook,WorkbookToolError}=create();
  let session;
  try{
    session=openWorkbook(later.bytes,'xlsx','Later',{tools:['explain_change','compare_range','preview_restore','preview_inputs','check_cells'],formulas:true},clock,
      {kind:'xlsx',source:prior.bytes,name:'Earlier'});
  }catch{return {status:'open',map:null,target:null}}
  let explanation,receipt;
  try{
    explanation=session.call('explain_change',{address:window.address,...options});
  }catch(e){
    if(!(e instanceof WorkbookToolError))return {status:'failure'};
    receipt={status:refusal.find(([,regex])=>regex.test(e.message))?.[0]||'other'};
  }
  function mapCall(includeValues){
    try{
      return session.call('compare_range',{range:window.range,show:'all',limit:32,includeValues});
    }catch(e){
      if(e instanceof WorkbookToolError)return null;
      throw e;
    }
  }
  let stage='proof';
  try{
    receipt??=validateExplanation(explanation,prior.value,later.value);
    if(explanation?.resultType||explanation?.replacement){
      stage='source';
      const {replacement,revisedFormula:address,dateSystem}=explanation;
      const identity=spawnSync('python3',[join(here,'change-source.py'),base],{
        input:JSON.stringify({a,b,address,replacement,dateSystem}),timeout:30000
      });
      assert.equal(identity.status,0,'Could not confirm the epoch or formula replacement in the original XML');
      const verification=session.call('check_cells',{checks:[{address:window.address,expected:explanation.current}]});
      assert(verification.ok&&verification.items[0].actual.type==='number');
      assert.equal(verification.items[0].actual.value,explanation.current);
    }
    stage='map';
    const plain=mapCall(false),full=mapCall(true);
    assert.equal(!!plain,!!full);
    const map=plain&&validateMap(window,plain,full,explanation,prior.value,later.value);
    stage='target';
    return {...receipt,map,target:checkTarget(session,explanation,receipt,WorkbookToolError)};
  }catch{return {status:'invalid',stage}}
}
function readerIdentity(path){
  const data=readFileSync(path);
  const m=/new WebAssembly\.Module\(Buffer\.from\('([A-Za-z0-9+/=]+)','base64'\)\)/.exec(data.toString());
  assert(m,'Expected an offline workbook reader. Rebuild the agent.');
  return {reader:sha(data),wasm:sha(Buffer.from(m[1],'base64'))};
}
function inputs(path=reader){
  return {...readerIdentity(path),clock,timeoutMs,options,index:indexDigest,selection:selectedHash,tools:tools(),node:process.version};
}
function replayOne(worker,record){
  return new Promise(resolve=>{
    const receive=reply=>{
      clearTimeout(timer);
      worker.off('error',failed);worker.off('exit',failed);worker.off('message',receive);
      resolve(reply);
    };
    const failed=()=>receive({status:'worker'});
    const timer=setTimeout(()=>receive({status:'timeout'}),timeoutMs);
    worker.once('message',receive);worker.once('exit',failed);worker.once('error',failed);worker.postMessage(record);
  });
}
async function replay({sample=false,resume=false}={}){
  const path=sample&&process.env.KH_TEST_READER?resolve(process.env.KH_TEST_READER):reader;
  const header=inputs(path);
  if(!sample)assert.equal(header.wasm,installed().wasmSha256,'Rebuild the workbook agent with the installed engine.');
  const {pairs,files}=loadCases(root);
  let start=0;
  if(!sample&&resume&&existsSync(results)){
    const lines=readFileSync(results,'utf8');
    assert(lines.endsWith('\n'),'Truncated results');
    const [head,...rows]=lines.trim().split('\n').map(line=>JSON.parse(line));
    assert.deepEqual(head,header,'Different environment or reader. Start a new replay.');
    for(const [i,r] of rows.entries())assert(r.index===i&&statuses.includes(r.status));
    start=rows.length;assert(start<=pairs.length);
  }else if(!sample)writeFileSync(results,JSON.stringify(header)+'\n');
  // A reproducible small run crosses several workbook families and all
  // three roles. It cannot replace a complete receipt.
  const small=new Set([0,1,2,13,19,23,28,38,49,82,87,93,111,141,207,252,298,328,371,372,412,429,431,462,466,619,641,704,705,706,707,708,963,1299,1447,1482,1830,1901,1909]);
  const totals={};
  let worker;
  try{
    for(let index=start;index<pairs.length;index++){
      if(sample&&!small.has(index))continue;
      const pair=pairs[index];
      if(!worker)worker=new Worker(new URL(import.meta.url),{workerData:{path,hash:header.reader},
        resourceLimits:{maxOldGenerationSizeMb:1850}});
      const result=await replayOne(worker,{...pair,firstHash:files.get(pair.a).answers,secondHash:files.get(pair.b).answers});
      if(result.status==='source')throw Error('Source digest, reader or address mismatch at pair '+index);
      const row={index,...result};
      if(['timeout','worker','failure','invalid'].includes(row.status))
        console.log('Inspect pair',index,row.status,row.stage||'reader');
      if(sample)console.log(JSON.stringify(row));
      else appendFileSync(results,JSON.stringify(row)+'\n');
      totals[row.status]=(totals[row.status]??0)+1;
      if((index+1)%100===0)console.log('Through pair',index+1,totals);
      if((index+1)%40===0||['timeout','worker','failure','invalid'].includes(row.status)){
        await worker.terminate();worker=null;
      }
    }
  }finally{if(worker)await worker.terminate()}
  assert.deepEqual(inputs(path),header,'Build changed during replay.');
  console.log('This pass',totals);
  assert(!totals.invalid&&!totals.worker&&!totals.failure&&!totals.timeout,'Inspect failed pairs.');
}
if(!isMainThread){
  const ready=digest(workerData.path)===workerData.hash;
  const create=ready?createRequire(import.meta.url)(workerData.path):null;
  parentPort.on('message',record=>{
    try{parentPort.postMessage(runPair(create,record))}
    catch{parentPort.postMessage({status:'source'})}
  });
}else if(process.argv[1]&&import.meta.url===pathToFileURL(resolve(process.argv[1])).href){
  const flag=process.argv[2];
  assert(process.argv.length<=3&&[undefined,'--resume','--sample'].includes(flag));
  await replay({sample:flag==='--sample',resume:flag==='--resume'});
}
export {statuses,tools,inputs,timeoutMs,clock,root,results,options};
