"use strict";
const selectFile=name=>/\.(csv|tsv|json|ndjson|jsonl)(\.gz)?$/i.test(name);
function selectSettings(dataset){
  if(!dataset.key||!selectFile(dataset.key)||dataset.sheets)throw Error("S3 Select reads one object. Use Bucket files for joins.");
  const {header="USE",delimiter="auto"}=dataset.select;
  if(!["USE","NONE","IGNORE"].includes(header)||!["auto",",","\t",";","|"].includes(delimiter))throw Error("Invalid S3 Select settings.");
  return {header,delimiter};
}
// Send parameters as a separate, typed array. VaultRows is a local extension
// that keeps empty-result headings, NULLs and integers above the JS safe limit.
function selectRequest(source,payload){
  const doc=asXml('<SelectObjectContentRequest xmlns="http://s3.amazonaws.com/doc/2006-03-01/"/>');
  const root=doc.documentElement;
  xmlChild(root,"Expression",{},payload.sql);
  xmlChild(root,"ExpressionType",{},"SQL");
  if(payload.params?.length)xmlChild(root,"VaultParameters",{},JSON.stringify(payload.params));
  const input=xmlChild(root,"InputSerialization"),output=xmlChild(root,"OutputSerialization");
  const filename=source.key.replace(/\.gz$/i,"");
  xmlChild(input,"CompressionType",{},filename!==source.key?"GZIP":"NONE");
  if(/\.[ct]sv$/i.test(filename)){
    const csv=xmlChild(input,"CSV"),{header,delimiter}=source.select;
    xmlChild(csv,"FileHeaderInfo",{},header);
    xmlChild(csv,"FieldDelimiter",{},delimiter==="auto"?(/\.tsv$/i.test(filename)?"\t":","):delimiter);
    xmlChild(csv,"AllowQuotedRecordDelimiter",{},"true");
  }else{
    xmlChild(xmlChild(input,"JSON"),"Type",{},/\.json$/i.test(filename)?"DOCUMENT":"LINES");
  }
  xmlChild(output,"VaultRows");
  xmlChild(xmlChild(root,"RequestProgress"),"Enabled",{},"true");
  if(Array.from(root.children).some(node=>["Expression","VaultParameters"].includes(node.localName)&&
      new TextEncoder().encode(node.innerHTML).length>8192))throw Error("S3 Select accepts up to 8 KiB each of SQL and cell values.");
  return new XMLSerializer().serializeToString(doc);
}
const eventCrcTable=Uint32Array.from({length:256},(_,n)=>{
  for(let bit=0;bit<8;bit++)n=(n>>>1)^((n&1)?0xedb88320:0);
  return n;
});
function eventCrc(bytes){
  let word=-1;
  for(let i=0;i<bytes.length;i++)word=(word>>>8)^eventCrcTable[(word^bytes[i])&255];
  return (~word)>>>0;
}
// Network boundaries have no relation to event boundaries. Check the
// prelude CRC before using its lengths and check each complete event before
// exposing any of the results to the worksheet.
async function selectEvents(response,report){
  if(!response.body||!response.headers.get("content-type")?.startsWith("application/vnd.amazon.eventstream"))
    throw Error("Expected an S3 event stream.");
  const reader=response.body.getReader(),decoder=new TextDecoder("utf-8",{fatal:true});
  const bytes=new Uint8Array(128*1024),view=new DataView(bytes.buffer),pieces=[];
  const bad=()=>Error("Incomplete or damaged S3 Select response.");
  let pending=0,needed=12,count=0,stats=null,ended=false;
  function consume(){
    if(ended||eventCrc(bytes.subarray(0,needed-4))!==view.getUint32(needed-4))throw bad();
    const head=12+view.getUint32(4);
    if(head>needed-4)throw bad();
    let pos=12;
    const text=n=>{
      if(pos+n>head)throw bad();
      const value=decoder.decode(bytes.subarray(pos,pos+n));
      pos+=n;return value;
    };
    const tags=new Map();
    while(pos<head){
      const key=text(bytes[pos++]);
      if(pos+3>head||bytes[pos++]!==7||tags.has(key))throw bad();
      const size=view.getUint16(pos);pos+=2;
      tags.set(key,text(size));
    }
    const data=bytes.subarray(head,needed-4),type=tags.get(":event-type");
    if(tags.get(":message-type")==="error")throw Error(tags.get(":error-message")||"S3 Select failed.");
    if(tags.get(":message-type")!=="event")throw bad();
    if(type==="End"){
      if(!stats||data.length||stats.returned!==count)throw bad();
      ended=true;return;
    }
    if(stats)throw bad();
    if(type==="Records"){
      count+=data.length;
      if(count>16*1024*1024)throw Error("Narrow your query to return less than 16 MiB.");
      pieces.push(data.slice());
    }else if(type==="Progress"||type==="Stats"){
      const doc=asXml(decoder.decode(data));
      const read=name=>{
        const val=s3Text(doc,name);if(!/^\d+$/.test(val))throw bad();return +val;
      };
      const dataSize={scanned:read("BytesScanned"),processed:read("BytesProcessed"),returned:read("BytesReturned")};
      if(type==="Stats")stats=dataSize;
      else report?.("Vault scanned "+readableSize(dataSize.scanned)+" · Receiving rows…");
    }else if(type!=="Cont")throw bad();
  }
  try{
    for(;;){
      const {done,value}=await reader.read();
      if(done)break;
      let pos=0;
      while(pos<value.length){
        const n=Math.min(needed-pending,value.length-pos);
        bytes.set(value.subarray(pos,pos+n),pending);pending+=n;pos+=n;
        if(pending<needed)continue;
        if(needed===12){
          if(eventCrc(bytes.subarray(0,8))!==view.getUint32(8))throw bad();
          needed=view.getUint32(0);
          if(needed<16||needed>bytes.length)throw bad();
        }else{consume();pending=0;needed=12}
      }
    }
    if(pending||!ended)throw bad();
  }catch(e){await reader.cancel().catch(()=>{});throw e}
  finally{reader.releaseLock()}
  const out=JSON.parse(decoder.decode(await new Blob(pieces).arrayBuffer()));
  if(!out||!Array.isArray(out.columns)||!Array.isArray(out.rows)||out.rows.length!==out.count||
     !out.columns.every(c=>typeof c==="string")||out.rows.some(r=>!Array.isArray(r)||r.length!==out.columns.length))throw bad();
  out.plan="S3 Select · "+readableSize(stats.scanned)+" scanned · "+readableSize(stats.returned)+" returned";
  return out;
}
async function selectObjectRows(host,source,payload){
  const req=selectRequest(source,payload);
  const res=await s3Call(host,"POST",objectPath(source.bucket,source.key),{select:"","select-type":"2",versionId:source.version},req,{"Content-Type":"application/xml"},true);
  return selectEvents(res,host.report);
}
