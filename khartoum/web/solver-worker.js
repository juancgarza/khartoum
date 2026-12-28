"use strict";
// Each solver run or formula preview has a cancellable Wasm instance. The worker
// receives a structured clone of the compiled module, never a workbook URL.
function runWorkbookWorker(calculate){
  self.onmessage=({data})=>{
    try{
      const runtime=new WebAssembly.Instance(data.module,{env:{kh_sheet_request(){throw Error('Unexpected macro call.')}}}).exports;
      runtime.__wasm_call_ctors();
      self.postMessage({answer:calculate(runtime,data.source,data.now)});
    }catch(e){self.postMessage({error:e.message||String(e)})}
  };
}
async function calculateInWorker(source,now,signal,operation){
  if(signal.aborted)throw Error(operation+' stopped.');
  const code='('+runWorkbookWorker.toString()+')('+runBloodWorkbook.toString()+')';
  const url=URL.createObjectURL(new Blob([code],{type:'text/javascript'}));
  try{
    const worker=new Worker(url);
    let abort;
    try{
      return await new Promise((resolve,reject)=>{
        abort=()=>reject(Error(operation+' stopped.'));
        signal.addEventListener('abort',abort,{once:true});
        worker.onerror=e=>reject(Error(e.message||operation+' worker stopped.'));
        worker.onmessageerror=()=>reject(Error(operation+' worker returned an unreadable result.'));
        worker.onmessage=({data})=>typeof data?.answer==='string'?resolve(data.answer):reject(Error(data?.error||operation+' worker returned no result.'));
        worker.postMessage({module:worksheetModule,source,now});
      });
    }finally{
      signal.removeEventListener('abort',abort);
      worker.terminate();
    }
  }finally{URL.revokeObjectURL(url)}
}
