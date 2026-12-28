"use strict";
// Validate saved object descriptors without loading a network adapter.
const awsEncode=s=>encodeURIComponent(s).replace(/[!'()*]/g,c=>"%"+c.charCodeAt(0).toString(16).toUpperCase());
function objectPath(bucket,key=""){
  if(!/^[a-z0-9][a-z0-9.-]{1,61}[a-z0-9]$/.test(bucket))throw Error("Enter a valid bucket name.");
  if(key==="."||key==="..")throw Error("Use the SDK for a key consisting only of a dot segment.");
  // Encode the whole key as one segment, including slashes, so browsers do not
  // normalize user-controlled path components during fetch.
  return "/"+bucket+(key?"/"+awsEncode(key):"");
}
const selectFile=name=>/\.(csv|tsv|json|ndjson|jsonl)(\.gz)?$/i.test(name);
function selectSettings(dataset){
  if(!dataset.key||!selectFile(dataset.key)||dataset.sheets)throw Error("S3 Select reads one object. Use Bucket files for joins.");
  const {header="USE",delimiter="auto"}=dataset.select;
  if(!["USE","NONE","IGNORE"].includes(header)||!["auto",",","\t",";","|"].includes(delimiter))throw Error("Invalid S3 Select settings.");
  return {header,delimiter};
}
// Folder queries run in an isolated in-browser database. Single files can
// also use S3 Select. Only the descriptor and SQL go into saved queries.
const isDataObject=name=>/\.(csv|tsv|json|jsonl|ndjson)$/i.test(name);
function objectSource(value){
  const fail=()=>{throw Error("Invalid bucket data source.")};
  if(!value||typeof value.bucket!=="string")fail();
  const single=typeof value.key==="string",item=single?value.key:value.prefix;
  if(typeof item!=="string"||new TextEncoder().encode(item).length>1024||item.includes("\0"))fail();
  if(single&&!isDataObject(item)&&!(value.select&&selectFile(item)))fail();
  objectPath(value.bucket,single?item:"");
  const out={bucket:value.bucket,...(single?{key:item}:{prefix:item}),sheets:value.sheets===true};
  if(value.version!=null){
    if(!single||typeof value.version!=="string"||!/^[A-Za-z0-9._-]{1,180}$/.test(value.version))fail();
    out.version=value.version;
  }
  if(value.select)out.select=selectSettings({...out,select:value.select});
  return out;
}

// Query snapshot checksums also use the event stream CRC.
const eventCrcTable=Uint32Array.from({length:256},(_,n)=>{
  for(let bit=0;bit<8;bit++)n=(n>>>1)^((n&1)?0xedb88320:0);
  return n;
});
function eventCrc(bytes){
  let word=-1;
  for(let i=0;i<bytes.length;i++)word=(word>>>8)^eventCrcTable[(word^bytes[i])&255];
  return (~word)>>>0;
}
