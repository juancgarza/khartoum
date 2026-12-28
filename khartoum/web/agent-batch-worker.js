'use strict';
// A short-lived worker reads one copy of the file. The only shared state
// is compiled code, never the open editor's workbook, caches or Wasm memory.
function agentBatchURL(){
  const source=Codec.unzlibSync(fromBase64("BATCH_READER_DATA"));
  return URL.createObjectURL(new Blob([source],{type:'text/javascript'}));
}
function agentFileSpec(file){
  const match=file.name.match(/\.(xlsx|khartoum)$/i);
  if(!match||file.size<1||file.size>64*1024*1024)return null;
  return {kind:match[1].toLowerCase(),name:file.name.slice(0,-match[0].length).trim()||'Workbook'};
}
async function agentReadFile(url,file,job,config,signal,budget=120000){
  const {index,verify,now}=config;
  const info=agentFileSpec(file);
  if(!info)return agentBatch.error(index,'file');
  if(signal?.aborted)throw new DOMException('Canceled','AbortError');
  const worker=new Worker(url);
  let timer,abort;
  try{
    return await new Promise((resolve,reject)=>{
      abort=()=>reject(new DOMException('Canceled','AbortError'));
      signal?.addEventListener('abort',abort,{once:true});
      timer=setTimeout(()=>resolve(agentBatch.error(index,'timeout')),budget);
      worker.onerror=e=>{e.preventDefault();resolve(agentBatch.error(index,'worker'))};
      worker.onmessageerror=()=>resolve(agentBatch.error(index,'worker'));
      worker.onmessage=e=>resolve(e.data);
      const tools=new Set(job.steps.map(s=>s.tool));
      if(tools.has('investigate')&&config.formulas===true)for(const name of investigationTools)tools.add(name);
      const grant={formulas:config.formulas===true,tools:[...tools]};
      worker.postMessage({module:worksheetModule,index:excelFunctions,file,job,grant,now,reference:config.reference,...info,
        options:{index,verify,locations:true}});
    });
  }finally{
    clearTimeout(timer);signal?.removeEventListener('abort',abort);worker.terminate();
  }
}
async function agentRunFiles(files,job,verify,signal,progress,formulas=false,reference=null,clock=null){
  agentRequire(files.length>0&&files.length<=128,'Choose 1 to 128 workbooks.');
  const url=agentBatchURL(),now=clock?.now??Date.now()/86400000+25569,results=[];
  try{
    for(const [i,file] of files.entries()){
      if(signal.aborted)throw new DOMException('Canceled','AbortError');
      const index=i+1;
      progress(i,results);
      const result=await agentReadFile(url,file,job,{index,verify,now,formulas,reference},signal);
      if(signal.aborted)throw new DOMException('Canceled','AbortError');
      results.push({...result,name:file.name});
    }
    return agentBatch.report(results,clock?.asOf);
  }finally{URL.revokeObjectURL(url)}
}
