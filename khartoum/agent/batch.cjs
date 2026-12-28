'use strict';
// Fan out at the operator boundary, never inside a tool. A worker gets one
// revision and an optional fixed baseline. Its memory goes away before the next file.
const {Worker}=require('node:worker_threads');
const {basename}=require('node:path');
const {opener,check,json,readFile,snapshot,validateRecipe}=require('./api.cjs');
const batch=require('../web/agent-batch.js');

function runWorker({data,reference,grant,now,job,options,trace},port){
  const events=[];
  const open=opener(data,grant,{now,reference,audit:trace?e=>events.push(e):undefined});
  port.postMessage({result:batch.run(open,job,options),events});
}
async function isolated(script,request,audit,budget=120000){
  const {index}=request.options;
  const worker=new Worker(script,{workerData:request,transferList:[request.data.source.buffer],
    execArgv:[],resourceLimits:{maxOldGenerationSizeMb:768}});
  let timer;
  try{
    return await new Promise(resolve=>{
      const fail=()=>resolve(batch.error(index,'worker'));
      timer=setTimeout(()=>resolve(batch.error(index,'timeout')),budget);
      worker.once('message',({result,events})=>{
        if(audit)for(const event of events)audit(event);
        resolve(result);
      });
      worker.once('error',fail);
      worker.once('exit',fail);
    });
  }finally{
    clearTimeout(timer);
    await worker.terminate();
  }
}
async function runBatch(script,[path,...paths],flags,grant,audit,clock){
  check(path&&paths.length>=1&&paths.length<=128,'Choose a recipe followed by 1 to 128 workbook paths.');
  check(!['model','steps','local-port','plan-out','recipe-out'].some(k=>flags[k]!==undefined),
    'Batch accepts read-only recipes with no model or output paths.');
  const job=json(readFile(path,65536).toString('utf8'));
  const steps=validateRecipe(job,grant);
  const attached=steps.some(s=>['compare_range','explain_change'].includes(s.tool)||s.tool==='compare_records'&&s.args.attached);
  check(!!flags.against===attached,attached?'Choose the reference workbook with --against.':
    'Use an attached comparison in this recipe or omit --against.');
  const reference=attached?snapshot(flags.against):undefined;
  if(flags['require-pass'])check(steps.some(s=>batch.isCheck(s.tool,s.args)),'No checks to enforce in this recipe.');
  const files=[],now=clock?.now??Date.now()/86400000+25569;
  for(const [i,name] of paths.entries()){
    const index=i+1;
    let result;
    try{
      const data=snapshot(name);
      const options={index,verify:flags.verify,locations:flags.details};
      result=await isolated(script,{kind:'workbook',data,reference,options,grant,job,now,trace:!!audit},audit);
    }catch{
      result=batch.error(index,'file');
    }
    if(flags.details)result.name=basename(name);
    files.push(result);
  }
  return batch.report(files,clock?.asOf);
}
module.exports={runWorker,runBatch,isolated};
