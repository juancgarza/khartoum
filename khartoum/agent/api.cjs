'use strict';
// This is the only file boundary for workbook data. Open each operator-selected
// file once. A tool or replay never receives a path or reads from disk.
const fs=require('node:fs'),path=require('node:path');
const createReader=require('./dist/workbook.cjs');
const batch=require('../web/agent-batch.js');
class UserError extends Error {}
function check(ok,message){if(!ok)throw new UserError(message)}
function readFile(file,limit){
  let handle;
  try{
    handle=fs.openSync(file,fs.constants.O_RDONLY|fs.constants.O_NONBLOCK);
    const stat=fs.fstatSync(handle);
    check(stat.isFile()&&stat.size>0&&stat.size<=limit,'Choose a nonempty regular file inside the size limit.');
    const bytes=Buffer.alloc(stat.size);
    let n=0;
    while(n<bytes.length){
      const count=fs.readSync(handle,bytes,n,bytes.length-n,n);
      check(count,'The selected file changed while opening.');
      n+=count;
    }
    const after=fs.fstatSync(handle);
    check(stat.size===after.size&&stat.mtimeMs===after.mtimeMs,'The selected file changed while opening.');
    return bytes;
  }catch(e){
    if(e instanceof UserError)throw e;
    throw new UserError('Could not read the selected file.');
  }finally{if(handle!==undefined)fs.closeSync(handle)}
}
function snapshot(file){
  const ext=path.extname(file).toLowerCase();
  check(['.xlsx','.khartoum'].includes(ext),'Choose an .xlsx or .khartoum file.');
  const name=path.basename(file).slice(0,-ext.length).trim()||'Workbook';
  return {source:readFile(file,64*1024*1024),kind:ext.slice(1),name};
}
function open(file,grant={},options={}){
  if(options.against!==undefined)check(options.against&&(!grant.tools||grant.tools.some(name=>['compare_records','compare_range','explain_change','preview_restore'].includes(name))),
    'Choose a reference workbook and grant compare_records, compare_range, explain_change or preview_restore for --against.');
  const reference=options.against===undefined?undefined:snapshot(options.against);
  return opener(snapshot(file),grant,{...options,reference})();
}
function opener({source,kind,name},grant={},options={}){
  const frozen=structuredClone(grant),now=options.now??Date.now()/86400000+25569;
  const reference=options.reference;
  const fresh=()=>newSession(source,kind,name,frozen,now,options.audit,reference);
  return ()=>{
    const {checkPlan,...session}=fresh();
    function review(plan,job,{verify=false,details=false}={}){
      const first=checkPlan(plan,job),report=batch.proposal(first,details);
      if(verify){
        const second=fresh().checkPlan(plan,job);
        // Compare the complete private receipts including all returned values
        // and evidence, even when the public summary hides issue locations.
        check(JSON.stringify(first)===JSON.stringify(second),'Fresh proposal review returned different results.');
        report.verification={identical:true,steps:report.steps.length,replays:1};
      }
      return report;
    }
    function verifyCall(tool,args,first){
      const second=fresh().call(tool,args);
      check(JSON.stringify(first)===JSON.stringify(second),'Fresh replay returned different results.');
      return {identical:true,steps:1,replays:1};
    }
    return Object.freeze({...session,review,verifyCall});
  };
}
function newSession(source,kind,name,grant,now,audit,reference){
  const reader=createReader();
  function safe(action,fallback){
    try{return action()}
    catch(e){throw new UserError(e instanceof reader.WorkbookToolError?e.message:fallback)}
  }
  const session=safe(()=>reader.openWorkbook(source,kind,name,grant,now,reference),'Could not load this workbook. Check it in Khartoum.');
  const allowed=new Set(session.tools().map(t=>t.name));
  function call(name,args={}){
    const started=performance.now();
    let ok=false;
    try{
      const result=safe(()=>session.call(name,args),'The requested calculation could not be completed.');
      ok=true;return result;
    }finally{
      if(audit)audit({tool:allowed.has(name)?name:'unavailable',ok,ms:Math.round(performance.now()-started)});
    }
  }
  const recipes=Object.freeze({...session.recipes,
    validate:job=>safe(()=>session.recipes.validate(job),'Invalid recipe.'),
    assertions:job=>safe(()=>session.recipes.assertions(job),'Invalid checks.'),
    capture:range=>safe(()=>session.recipes.capture(range,call),'Unable to capture this range.')});
  function verify(job,first){
    const config=structuredClone(job);
    const receipt=first||batch.replay({recipes,call},config);
    const fresh=newSession(source,kind,name,grant,now,audit,reference);
    const result=batch.verify(receipt,batch.replay(fresh,config));
    check(result.identical,'Fresh replay returned different results'+(result.step?' at step '+result.step:'')+'.');
    return result;
  }
  function checkPlan(plan,job){
    const started=performance.now();
    let ok=false;
    try{
      const result=safe(()=>session.checkPlan(plan,job),'Unable to check the proposal in this workbook.');
      ok=true;return result;
    }finally{
      if(audit)audit({tool:'review',ok,ms:Math.round(performance.now()-started)});
    }
  }
  const planQuestion=(target,text)=>safe(()=>session.planQuestion(target,text),'Could not interpret this question.');
  return Object.freeze({tools:session.tools,call,recipes,verify,checkPlan,planQuestion});
}
function json(source){
  check(Buffer.byteLength(source)<=65536,'Use at most 64 KiB of JSON.');
  try{return JSON.parse(source)}
  catch{throw new UserError('Invalid JSON. Use a JSON object for tool arguments.')}
}
function saveNew(file,data){
  let raw=JSON.stringify(data,null,2)+'\n';
  if(data.format==='khartoum.recipe/v1'&&Buffer.byteLength(raw)>65536)raw=JSON.stringify(data);
  try{fs.writeFileSync(file,raw,{flag:'wx',mode:0o600})}
  catch(e){throw new UserError(e.code==='EEXIST'?'File already exists. Choose a new name.':'Could not create the output file.')}
}
// Reserve both names before writing a paired plan and assertion recipe.
// Never replace an existing path, even when the names alias one another.
function savePair(planFile,plan,checkFile,job){
  check(plan&&job,'A proposal and its checks are required.');
  const opened=[];
  try{
    for(const file of [planFile,checkFile]){
      const fd=fs.openSync(file,'wx',0o600);
      opened.push({file,fd});
    }
    for(const [i,data] of [plan,job].entries())fs.writeFileSync(opened[i].fd,JSON.stringify(data,null,2)+'\n');
  }catch(e){
    for(const {file,fd} of opened)try{
      const created=fs.fstatSync(fd),named=fs.lstatSync(file);
      if(created.dev===named.dev&&created.ino===named.ino)fs.unlinkSync(file);
    }catch{}
    throw new UserError(e.code==='EEXIST'?'File already exists. Choose two new names.':'Could not create the output files.');
  }finally{for(const {fd} of opened)fs.closeSync(fd)}
}
function validateRecipe(job,grant){
  const reader=createReader();
  try{return reader.validateRecipe(job,grant)}
  catch(e){throw new UserError(e instanceof reader.WorkbookToolError?e.message:'Invalid recipe.')}
}
module.exports={open,opener,snapshot,check,UserError,json,readFile,saveNew,savePair,replay:batch.replay,validateRecipe};
