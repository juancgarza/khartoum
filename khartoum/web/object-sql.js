"use strict";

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
function datasetLabel(data){
  return (data.select?"S3 Select · ":"")+data.bucket+"/"+(data.key||data.prefix||"")+(data.key?"":"*")+(data.version?" · pinned version":"");
}
function openObjectQuery(host,dataset){
  const zipped=/\.gz$/i.test(dataset.key);
  const source=objectSource(zipped&&!dataset.select?{...dataset,select:{}}:dataset);
  const ui=studioDialog(source.key?"Query this file":"Query a folder");
  const prefix=source.key?null:textInput("Key prefix",source.prefix);
  const join=checkBox("Include workbook sheets for joins",source.sheets);
  const remote=checkBox("Run S3 Select in Vault",!!source.select);
  const csv=/\.[ct]sv(\.gz)?$/i.test(source.key);
  const header=selectInput("First row",[["USE","Use as headers"],["NONE","Keep as data"],["IGNORE","Skip first row"]],source.select?.header||"USE");
  const delimiter=selectInput("Field separator",[["auto","From extension"],[",","Comma"],["\t","Tab"],[";","Semicolon"],["|","Pipe"]],source.select?.delimiter||"auto");
  const options=group(labelled("First row",[header]),labelled("Field separator",[delimiter]));
  const detail=source.key?datasetLabel({...source,select:null}):"Combine CSV, TSV, JSON and JSON Lines files under this prefix by column name.";
  ui.content.append(element("p","",detail));
  if(prefix)ui.content.append(labelled("Key prefix",[prefix]));
  else ui.content.append(remote.row,options);
  const hint=element("p");
  ui.content.append(join.row,hint);
  remote.el.disabled=zipped;
  function sync(){
    options.hidden=!remote.el.checked||!csv;
    join.row.hidden=remote.el.checked;
    hint.textContent=remote.el.checked?
      (zipped?"Vault decompresses this file. ":"")+"Query S3Object in Vault and download just the result. Cell parameters are sent with the query. Up to 16 MiB of uncompressed data and 50,000 rows.":
      "Query files in your browser. Each row includes _key, _row and _version. Up to 100 files and 12 MiB per query.";
  }
  remote.el.onchange=sync;sync();
  ui.open("Open SQL",()=>{
    if(prefix)source.prefix=prefix.value;
    source.sheets=!remote.el.checked&&join.el.checked;
    if(remote.el.checked)source.select={header:header.value,delimiter:delimiter.value};
    else delete source.select;
    const dataset=objectSource(source);
    const saved=host.options.source==="objects"?host.options.saved:null;
    const keep=saved&&!!saved.dataset?.select===!!dataset.select;
    host.go("sql",{source:"objects",dataset,table:dataset.select?"S3Object":"files",saved:keep?{...saved,dataset}:undefined});
  },prefix);
}
async function dataObjects(host,source){
  if(source.key)return [{key:source.key,version:source.version}];
  const files=[];
  let token=null,seen=0;
  do{
    const page=await s3Call(host,"GET",objectPath(source.bucket),{"list-type":2,prefix:source.prefix,"max-keys":500,"continuation-token":token});
    for(const entry of s3Rows(page,"Contents")){
      const key=s3Text(entry,"Key");
      if(!isDataObject(key))continue;
      files.push({key,etag:s3Text(entry,"ETag"),size:+s3Text(entry,"Size")});
      if(files.length>100)throw Error("This prefix matches more than 100 data files. Narrow the prefix.");
    }
    token=s3Text(page,"NextContinuationToken");
    if(++seen>=10&&token)throw Error("This prefix spans over 5,000 objects. Choose a narrower prefix.");
  }while(token);
  if(!files.length)throw Error("No CSV, TSV, JSON or JSON Lines objects match this prefix.");
  return files;
}
function fileNumber(text){
  // Preserve text identifiers such as 001 and integers beyond JS precision.
  if(!/^-?(?:0|[1-9]\d*)(?:\.\d+)?(?:[Ee][+-]?\d+)?$/.test(text))return text;
  const n=Number(text);
  return Number.isFinite(n)&&(!Number.isInteger(n)||Number.isSafeInteger(n))?n:text;
}
function jsonRecord(text){
  return JSON.parse(text,(_key,v,context)=>typeof v==="number"&&Number.isInteger(v)&&!Number.isSafeInteger(v)&&context?.source?context.source:v);
}
function fileRecords(key,source,register,append){
  const text=source.replace(/^\ufeff/,"");
  if(/\.(csv|tsv)$/i.test(key)){
    const rows=csvRows(text,/\.tsv$/i.test(key)?"\t":",");
    const head=rows.shift();
    if(!head?.length||!head.some(c=>c.trim()))throw Error("The first row needs column names.");
    const cols=columnLabels(head).map(register);
    for(const [index,input] of rows.entries()){
      if(input.length===1&&input[0]===""&&head.length>1)continue;
      if(input.length!==head.length)throw Error("Record "+(index+2)+" has "+input.length+" fields. Expected "+head.length+".");
      append(cols,input.map(v=>v===""?null:fileNumber(v)),index+2);
    }
    return;
  }
  const lines=/\.(ndjson|jsonl)$/i.test(key);
  const json=lines?text.split(/\r?\n/):jsonRecord(text),items=Array.isArray(json)?json:[json];
  for(const [index,line] of items.entries()){
    if(lines&&!line.trim())continue;
    const record=lines?jsonRecord(line):line;
    if(!record||Array.isArray(record)||typeof record!=="object")throw Error("Use an object, an array of objects, or a JSON object per line.");
    const fields=Object.keys(record),cols=columnLabels(fields).map(register);
    const values=fields.map(k=>{
      const v=record[k];
      if(v==null)return null;
      if(typeof v==="number"&&!Number.isFinite(v))throw Error("Number exceeds SQLite precision.");
      return typeof v==="boolean"?Number(v):typeof v==="object"?JSON.stringify(v):v;
    });
    append(cols,values,index+1);
  }
}
async function filesTable(host,source){
  const limit=12*1024*1024,files=await dataObjects(host,source);
  const columns=[],types=[],labels=new Map(),rows=[];
  const extras=["_key","_row","_version"];
  function register(label){
    const id=label.toLowerCase();
    if(extras.includes(id))throw Error("Rename the reserved column "+label+".");
    if(labels.has(id))return labels.get(id);
    if(columns.length>=253)throw Error("Files may have 253 data columns in total.");
    const i=columns.length;columns.push(label);types.push(null);labels.set(id,i);return i;
  }
  let total=0;
  function checkSize(){
    if(rows.length>50000||(columns.length+3)*rows.length>blockLimit)
      throw Error("Narrow the prefix to at most 50,000 rows and 250,000 cells.");
  }
  const over=()=>{throw Error("Combined input exceeds 12 MiB. Choose a smaller data set.")};
  if(files.reduce((n,f)=>n+(f.size||0),0)>limit)over();
  for(const [index,file] of files.entries()){
    host.report?.("Reading file "+(index+1)+" of "+files.length+" · "+file.key);
    const path=objectPath(source.bucket,file.key);
    const response=await s3Call(host,"GET",path,{versionId:file.version},undefined,file.etag?{"If-Match":file.etag}:{},true);
    if(Number(response.headers.get("content-length"))+total>limit){await response.body?.cancel();over()}
    const bytes=await response.arrayBuffer();
    total+=bytes.byteLength;
    if(total>limit)over();
    const version=response.headers.get("x-amz-version-id")||null;
    function append(indices,values,row){
      const record=[];
      for(let i=0;i<indices.length;i++){
        const col=indices[i],v=values[i];record[col]=v;
        if(v==null)continue;
        const kind=typeof v==="string"?"TEXT":Number.isInteger(v)?"INTEGER":"REAL";
        types[col]=kind==="TEXT"||types[col]==="TEXT"?"TEXT":kind==="REAL"||types[col]==="REAL"?"REAL":"INTEGER";
      }
      rows.push({record,key:file.key,version,row});checkSize();
    }
    try{fileRecords(file.key,new TextDecoder("utf-8",{fatal:true}).decode(bytes),register,append);checkSize()}
    catch(e){throw Error(file.key+" · "+e.message)}
  }
  if(!columns.length)throw Error("No usable columns found in the selected files.");
  const values=rows.map(({record,key,row,version})=>{
    record.length=columns.length;record.push(key,row,version);return record;
  });
  return {table:"files",mode:"create",columns:columns.concat(extras),types:types.map(t=>t||"TEXT").concat(["TEXT","INTEGER","TEXT"]),rows:values};
}

async function queryObjects(dataset,payload,signal,connection={}){
  const source=objectSource(dataset);
  if(source.select)return selectObjectRows({...connection,signal},source,payload);
  const files=await filesTable({...connection,signal},source);
  const tables=source.sheets?queryTables():[];
  if(tables.some(t=>t.table.toLowerCase()==="files"))throw Error("Rename the worksheet called files before joining to a bucket.");
  connection.report?.("Running SQL over "+files.rows.length.toLocaleString()+" records…");
  const output=await localSQL("query",payload,new Uint8Array(),[files,...tables],signal);
  return output.result;
}
