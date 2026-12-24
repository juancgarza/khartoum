"use strict";
/* Blood license */

// This function is turned into a Blob worker. A worker owns one isolated
// database session and can be terminated without affecting later queries.
function bloodSqlWorker() {
  const encoder = new TextEncoder(), decoder = new TextDecoder();
  function execute(engine, image, op, payload) {
    const input=encoder.encode(JSON.stringify(payload));
    if(input.length>16777216)throw Error("The SQL request exceeds 16 MiB. Use a smaller range.");
    if(image.length>33554432)throw Error("Workbook databases are limited to 32 MiB.");
    const seed=crypto.getRandomValues(new Uint8Array(16));
    const now=BigInt(Date.now())*1000000n;
    let capacity=Math.max(65536,image.length+16384);
    for(;;){
      const size=16+input.length+image.length+capacity;
      const p=engine.blood_alloc(size,16);
      if(!p)throw Error("The database needs more memory.");
      try{
        const m=new Uint8Array(engine.memory.buffer);
        const sql=p+16,db=sql+input.length,out=db+image.length;
        m.set(seed,p);m.set(input,sql);m.set(image,db);
        const n=engine.vault_sql(p,16,sql,input.length,db,image.length,op,now,out,capacity);
        if(n>capacity){capacity=n;continue}
        const data=new Uint8Array(engine.memory.buffer,out,n),split=data.indexOf(10);
        if(split<0)throw Error("Invalid response from the database.");
        const result=JSON.parse(decoder.decode(data.subarray(0,split)));
        if(result.error)throw Error(result.error);
        return {result,image:data.length>split+1?data.slice(split+1):null};
      }finally{engine.blood_free(p,size)}
    }
  }
  self.onmessage=({data})=>{
    try{
      const engine=new WebAssembly.Instance(data.module,{}).exports;
      engine.__wasm_call_ctors?.();
      let image=data.image;
      for(const table of data.tables){
        const block=execute(engine,image,2,table);
        if(!block.image)throw Error("Failed to materialize "+table.table);
        image=block.image;
      }
      const output=execute(engine,image,data.op,data.payload);
      self.postMessage(output,output.image?[output.image.buffer]:[]);
    }catch(error){self.postMessage({error:error?.message||String(error)})}
  };
}
function fromBase64(text){
  if(Uint8Array.fromBase64)return Uint8Array.fromBase64(text);
  return Uint8Array.from(atob(text),ch=>ch.charCodeAt(0));
}
function toBase64(bytes){
  if(bytes.toBase64)return bytes.toBase64();
  const blocks=[];
  for(let i=0;i<bytes.length;i+=32768)blocks.push(String.fromCharCode(...bytes.subarray(i,i+32768)));
  return btoa(blocks.join(""));
}
let databaseModule;
const databaseActions={query:0,execute:1,tables:2,schema:3,verify:4};
async function localSQL(op,payload={},image=new Uint8Array(),tables=[],signal){
  databaseModule??=WebAssembly.compile(Codec.unzlibSync(fromBase64("VAULT_WASM")));
  const module=await databaseModule;
  const code="("+bloodSqlWorker.toString()+")()";
  const url=URL.createObjectURL(new Blob([code],{type:"text/javascript"}));
  try{
    if(signal?.aborted)throw Error("Query canceled.");
    const worker=new Worker(url);
    try{
      return await new Promise((resolve,reject)=>{
        const stop=()=>reject(Error("Query canceled."));
        const timer=setTimeout(()=>reject(Error("Query exceeded 45 seconds. Try a smaller range or add a LIMIT.")),45000);
        const clean=()=>{clearTimeout(timer);signal?.removeEventListener("abort",stop)};
        signal?.addEventListener("abort",stop,{once:true});
        worker.onerror=e=>{clean();reject(Error(e.message||"The database worker stopped."))};
        worker.onmessage=({data})=>{clean();data.error?reject(Error(data.error)):resolve(data)};
        worker.postMessage({module,image,op:databaseActions[op],payload,tables});
      })
    }finally{worker.terminate()}
  }finally{URL.revokeObjectURL(url)}
}
function storeImage(bytes,name){
  if(bytes.length>33554432)throw Error("Workbook databases are limited to 32 MiB.");
  return {name,size:bytes.length,zlib:toBase64(Codec.zlibSync(bytes,{level:4}))};
}
function validateImage(image){
  if(image!=null&&(!image||typeof image.name!=="string"||image.name.length>256||
    typeof image.zlib!=="string"||image.zlib.length>46000000||!Number.isInteger(image.size)||
    image.size<100||image.size>33554432))throw Error("Invalid workbook database.");
}
function databaseBytes(image=book.database){
  if(!image)return new Uint8Array();
  validateImage(image);
  const data=Codec.unzlibSync(fromBase64(image.zlib),{out:new Uint8Array(image.size)});
  if(data.length!==image.size||new TextDecoder().decode(data.subarray(0,16))!=="SQLite format 3\0")
    throw Error("Invalid SQLite image.");
  return data;
}
