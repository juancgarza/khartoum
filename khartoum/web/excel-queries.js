"use strict";
const queryMetadataNS='urn:khartoum:worksheet-queries:1';
const queryMashupNS='http://schemas.microsoft.com/DataMashup';
function queryPartXML(bytes){
  const encoding=bytes[0]===255&&bytes[1]===254?'utf-16le':bytes[0]===254&&bytes[1]===255?'utf-16be':'utf-8';
  const text=new TextDecoder(encoding,{fatal:true}).decode(bytes);
  if(!text.includes(queryMetadataNS)&&!text.includes(queryMashupNS))return;
  if(/<!DOCTYPE|<!ENTITY/i.test(text))throw Error('Unsupported query XML.');
  const doc=new DOMParser().parseFromString(text,'application/xml');
  if(firstTag(doc,'parsererror'))throw Error('Invalid query XML.');
  return doc.documentElement;
}
function querySectionStream(root){
  // MS-QDEFF §2.2–2.3. Only the formula part of the embedded OPC package
  // is needed. Credentials, permissions and evaluation caches are ignored.
  const raw=fromBase64(root.textContent.replace(/\s/g,''));
  if(raw.length<8)throw Error('Truncated query.');
  const head=new DataView(raw.buffer,raw.byteOffset,raw.byteLength);
  const size=head.getUint32(4,true);
  if(head.getUint32(0,true)!==0||size>raw.length-8||size<22)throw Error('Unknown query package.');
  const name='Formulas/Section1.m';
  let length=-1,parts=0;
  const files=Codec.unzipSync(raw.subarray(8,8+size),{filter(entry){
    if(++parts>1024)throw Error('Too many parts in the query.');
    if(entry.name!==name)return false;
    if(length!==-1||entry.originalSize>1048576)throw Error('Unsupported query length.');
    length=entry.originalSize;return true;
  }});
  if(!files[name]||files[name].length!==length)throw Error('Missing M section.');
  return new TextDecoder('utf-8',{fatal:true}).decode(files[name]);
}
function localConnections(entries,extraKind=null){
  const known=new Map(entries.map(entry=>[entry.name.toUpperCase(),entry]));
  const accepted=new Set(),failed=new Set();
  function local(plan,path=new Set()){
    for(const source of planSources(plan)){
      if(['range','sheet','current','series'].includes(source.kind))continue;
      if(extraKind&&source.kind===extraKind)continue;
      if(source.kind!=='connection')return false;
      const item=known.get(source.name.toUpperCase());
      if(!item||path.has(item)||path.size>=32||failed.has(item))return false;
      if(accepted.has(item))continue;
      path.add(item);const ok=local(item.plan,path);path.delete(item);
      if(!ok){failed.add(item);return false}
      accepted.add(item);
    }
    return true;
  }
  return local;
}
function readQueryMashup(target,root,warnings){
  const queries=readQuerySection(querySectionStream(root));
  const known=new Set(queries.map(q=>q.name).filter(Boolean));
  const aliases=new Map(queries.filter(q=>q.node&&queryLambda(q.node)).map(q=>[q.name,q.node]));
  const records=[],seen=new Set(),requests=queryFileCompiler();
  for(const {name,node} of queries){
    if(!node||!name?.trim()||name.length>255||seen.has(name.toUpperCase()))continue;
    try{
      const plan=compileQuery(node,target,known,aliases,requests);
      records.push({name,plan});seen.add(name.toUpperCase());
    }catch{/* Unsupported operations are never partially executed. */}
  }
  const local=localConnections(records),saved=records.filter(c=>local(c.plan));
  if(saved.length)target.transforms=saved;
  const pending=deferQueryFiles(target,records,saved,warnings);
  const skipped=queries.length-saved.length-pending;
  if(skipped)warnings.add(skipped+' Power Query '+(skipped===1?'definition needs':'definitions need')+' unsupported M operations or data sources. Existing cells were kept.');
  if(saved.length)warnings.add('Imported '+saved.length+' local Power Query '+(saved.length===1?'definition':'definitions')+' as connections. Use Data → Queries & Connections to preview or load.');
  return {count:queries.length,imported:saved.length};
}
// Regular Excel exports contain results and a small, inert Khartoum part.
// Include only worksheet-local plans, never SQL, snapshots of source files,
// server parameters, the original M program or any Excel connection strings.
function localQueryPlan(plan){
  validTransform(plan);
  function source(input){
    const {kind,name,ref,header}=input;
    if(kind==='range'||kind==='sheet')return {kind,ref,header};
    if(kind==='series')return validQuerySeries(input);
    if(kind==='connection')return {kind,name};
    if(kind==='current')return {kind};
    throw Error('External data source in a local query.');
  }
  return {source:source(plan.source),steps:plan.steps.map(step=>{
    const {op,mode,fields,labels,args,count,delta,ignoreCase,other}=step;
    return {op,mode,fields,labels,args,count,delta,ignoreCase,...other?{other:source(other)}:{}};
  })};
}
function querySignature(s,width,height,left=0,top=0,exportIndex=-1){
  safeArea(left,top,left+width-1,top+height-1);
  // A normal edit in Excel may have replaced the output. Do not silently
  // reclaim a changed or moved rectangle during a later refresh in Khartoum.
  const snapshot=[];
  for(let y=0;y<height;y++){
    const row=s.rows[y+top]||[];
    for(let x=0;x<width;x++){
      const raw=String(row[x+left]??'');
      // Use the actual cell representation written to SpreadsheetML.
      // A date typed as ISO text is exported as a serial with a number
      // format. Quoted identifiers and booleans must remain distinct.
      if(exportIndex<0||!raw){snapshot.push(raw);continue}
      const cell=model.getCell(exportIndex,y+top+1,x+left+1);
      if(inputText(raw).startsWith('=')){snapshot.push(raw);continue}
      snapshot.push(cell?.type===2?storedExcelText(cell.text):cell?.text??'');
    }
  }
  return eventCrc(Codec.strToU8(JSON.stringify(snapshot)));
}
function writeLocalQueries(files,rels,warnings){
  const entries=book.transforms||[],linked=book.sheets.filter(s=>s.query?.source==='transform');
  if(!entries.length&&!linked.length)return;
  const local=localConnections(entries);
  const records=entries.filter(s=>local(s.plan)).map(c=>({name:c.name,plan:localQueryPlan(c.plan)}));
  const links=linked.filter(s=>local(s.query.plan)).map(s=>{
    const {width,height,plan}=s.query;
    return {name:s.name,width,height,check:querySignature(s,width,height,0,0,book.sheets.indexOf(s)),plan:localQueryPlan(plan)};
  });
  if(entries.length!==records.length||links.length!==linked.length)warnings.add('File and SQL queries were saved as cells only. Keep a Khartoum workbook to refresh those inputs.');
  if(!records.length&&!links.length)return;
  const part=newDocument('queries',queryMetadataNS);
  const tables=queryTableLinks().filter(({t})=>records.some(c=>c.name===t.queryName)).map(({s,t})=>{
    const [l,top,r,d]=t.range;
    return {table:t.name,name:t.queryName,check:querySignature(s,r-l+1,d-top+1,l,top,book.sheets.indexOf(s))};
  });
  part.documentElement.textContent=JSON.stringify({records,links,tables});
  let i=1;while(files['customXml/item'+i+'.xml'])i++;
  const path='customXml/item'+i+'.xml';
  savePart(files,path,part);
  if(files[path].length>2097152){
    delete files[path];warnings.add('Query metadata exceeded 2 MiB. The results were kept.');return;
  }
  addRelationship({rels},'customXml','../'+path);
}
function readLocalQueries(target,root,warnings){
  const {records,links,tables=[]}=JSON.parse(root.textContent);
  if(!Array.isArray(tables)||tables.length>8192)throw Error('Invalid table links.');
  if(!Array.isArray(records)||!Array.isArray(links)||links.length>target.sheets.length)throw Error('Invalid query list.');
  const transforms=records.map(c=>({name:c.name,plan:localQueryPlan(c.plan)}));
  validateTransforms({transforms});
  const local=localConnections(transforms);
  const selected=transforms.filter(c=>local(c.plan)),valid=new Map();
  for(const {name,width,height,plan,check} of links){
    const s=target.sheets.find(s=>s.name===name);
    const query={source:'transform',width,height,plan:localQueryPlan(plan)};
    validQuery(query);
    if(!s||valid.has(s)||!local(query.plan)||querySignature(s,width,height)!==check||
      (s.tables||[]).some(t=>overlap([0,0,width-1,height-1],t.range)))continue;
    valid.set(s,query);
  }
  const tableLinks=new Map();
  for(const {table,name,check} of tables){
    const hit=tableByName(table,target);
    if(!hit||!selected.some(c=>c.name===name))continue;
    const [l,top,r,d]=hit.table.range;
    if(querySignature(target.sheets[hit.i],r-l+1,d-top+1,l,top)===check)tableLinks.set(hit.table,name);
  }
  if(selected.length)target.transforms=selected;
  for(const [s,query] of valid)s.query=query;
  for(const [t,name] of tableLinks)t.queryName=name;
  if(selected.length!==records.length||valid.size!==links.length||tableLinks.size!==tables.length)warnings.add('Some query inputs or outputs changed. Their saved values were kept.');
}
function readWorksheetQueries(target,files,rels,warnings){
  let local,mashup;
  for(const link of rels.values()){
    if(link.type!=='customXml'||link.external||!files[link.target]||files[link.target].length>2097152)continue;
    try{
      const root=queryPartXML(files[link.target]);
      if(root?.namespaceURI===queryMetadataNS&&root.localName==='queries')local=root;
      else if(root?.namespaceURI===queryMashupNS&&root.localName==='DataMashup')mashup=root;
    }catch{/* Other applications also own custom XML parts. */}
  }
  try{
    if(local)readLocalQueries(target,local,warnings);
    else if(mashup){
      readQueryMashup(target,mashup,warnings);
      readQueryTables(target,files,rels,warnings);
    }
  }catch{warnings.add('The query definitions could not be imported. Saved cells were kept.')}
}
