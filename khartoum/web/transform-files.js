"use strict";
// A file query holds a typed snapshot and the choices needed to replace
// it. No file handles, paths, executable expressions or workbook objects.
const fileQueryLimit=32;
const querySeparators=['',',',';','\t','|'];
function validFilePick(p){
  const bad=()=>{throw Error('Invalid file import settings.')};
  if(p?.mode==='document'){
    if(p.format!=='csv'||!p.sep||!querySeparators.includes(p.sep)||![65001,1252,1200,1201].includes(p.encoding)||
       !Number.isInteger(p.width)||p.width<0||p.width>256||typeof p.multiline!=='boolean'||typeof p.extra!=='boolean')bad();
    return;
  }
  if(!p||!['workbook','combine'].includes(p.mode)||!['book','csv','json'].includes(p.format)||
    p.mode==='workbook'&&p.format!=='book'||!querySeparators.includes(p.sep)||
    ['header','origin','skip','union'].some(k=>typeof p[k]!=='boolean'))bad();
  if(p.format==='book'){
    if(!['sheet','table','name'].includes(p.object)||!p.item||typeof p.item!=='string'||p.item.length>512||
      typeof p.scope!=='string'||p.scope.length>64||typeof p.area!=='string'||p.area.length>64)bad();
    if(p.area)rangeOf(p.area);
  }
}
const csvEncodings={65001:'utf-8',1252:'windows-1252',1200:'utf-16le',1201:'utf-16be'};
function documentDescription(pick){
  const separator={',':'Comma',';':'Semicolon','\t':'Tab','|':'Pipe'}[pick.sep];
  return separator+' · '+csvEncodings[pick.encoding].toUpperCase()+' · '+
    (pick.width?pick.width+' columns'+(pick.extra?' · Reject extras':' · Ignore extras'):'Detect width')+
    (pick.multiline?' · Quoted line breaks':' · One line per row');
}
async function readQueryDocument(file,pick){
  validFilePick(pick);
  if(pick.mode!=='document'||!file||importFileKind(file.name)!=='csv'||file.size>transformDataLimit)
    throw Error('Choose a CSV, TSV or text file up to 16 MiB.');
  const bytes=await file.arrayBuffer();
  const text=new TextDecoder(csvEncodings[pick.encoding],{fatal:true}).decode(bytes);
  const rows=csvRows(text,pick.sep,blockLimit,pick.multiline);
  const found=rows.reduce((n,row)=>Math.max(n,row.length),0),width=pick.width||found;
  if(pick.extra&&found>width)throw Error('More columns than specified in the CSV query.');
  if(width>256||rows.length>50000||(rows.length+1)*width>blockLimit)throw Error('Reduce the number of CSV rows or columns.');
  // Csv.Document returns Column1, Column2, ... and leaves the first row
  // in the data. Header promotion is a separate, editable query step.
  const columns=seq(width).map(j=>'Column'+(j+1)),cells=[];
  // A present empty field is empty text. Only padding past the end of a row is null.
  for(const row of rows)for(let j=0;j<width;j++)cells.push(j<row.length?'s'+row[j]:'');
  const source={kind:'file',name:file.name,frame:{columns,cells},pick};
  validTransformSource(source);
  return source;
}
function importFileKind(name){
  if(officeFile(name)||/\.(khartoum|html)$/i.test(name))return 'book';
  if(/\.(csv|tsv|txt)$/i.test(name))return 'csv';
  if(/\.json$/i.test(name))return 'json';
}
function importFileGroups(files,folder){
  const groups=new Map();
  for(const file of files){
    const kind=importFileKind(file.name);
    if(!kind||file.name.startsWith('~$')||file.name.startsWith('.')||
      folder&&file.webkitRelativePath.split('/').some(part=>part.startsWith('.')))continue;
    if(!groups.has(kind))groups.set(kind,[]);
    groups.get(kind).push(file);
  }
  if(folder)for(const list of groups.values())list.sort((a,b)=>a.webkitRelativePath.localeCompare(b.webkitRelativePath,'en',{numeric:true}));
  return groups;
}
function checkFileBatch(files){
  if(!files.length)throw Error('Choose at least one supported file.');
  if(files.length>fileQueryLimit)throw Error('Choose up to '+fileQueryLimit+' files per batch.');
  if(files.reduce((n,f)=>n+f.size,0)>64*1024*1024)throw Error('Choose up to 64 MiB of files in total.');
}
function workbookObjects({items,source,computed}){
  const tables=[],sheets=[],names=[];
  // Use evaluated extents, including spilled answers. A formatted cell
  // at XFD1048576 must not inflate an otherwise small source.
  for(const {i,s,table} of items){
    if(s.hidden)continue;
    if(table){
      tables.push({object:'table',item:table.name,scope:'',i,range:tableBody(table),
        headings:table.columns.map(c=>c.name),label:'Table · '+table.name+' · '+s.name});
      continue;
    }
    let r=0,b=0;
    for(const key of computed.results[i].cells.keys()){
      r=Math.max(r,key%maxCols);b=Math.max(b,Math.floor(key/maxCols));
    }
    sheets.push({object:'sheet',item:s.name,scope:'',i,range:[0,0,r,b],label:'Sheet · '+s.name});
  }
  // Deliberately restrict named inputs to rectangular local references.
  // Dynamic definitions and external workbooks are never resolved here.
  for(const n of source.names||[]){
    if(n.hidden)continue;
    const match=/^=?(?:('(?:[^']|'')+'|[\p{L}\p{M}\p{N}_.]+)!)?(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)$/iu.exec(n.formula.trim());
    if(!match)continue;
    const tab=match[1]?.replace(/^'|'$/g,'').replaceAll("''","'").toUpperCase();
    const dest=sheets.find(s=>tab?s.item.toUpperCase()===tab:s.i===n.scope);
    if(!dest)continue;
    const scope=source.sheets[n.scope]?.name||'';
    let range;
    try{range=rangeOf(match[2])}catch{continue}
    names.push({object:'name',item:n.name,scope,i:dest.i,range,label:'Name · '+(scope?scope+'!':'')+n.name+' · '+dest.item});
  }
  return tables.concat(names,sheets);
}
function pickedObject(items,pick){
  return items.find(item=>item.object===pick.object&&item.item.toUpperCase()===pick.item.toUpperCase()&&
    item.scope.toUpperCase()===pick.scope.toUpperCase());
}
function importWorkbookBlock(opened,pick,items=workbookObjects(opened)){
  const item=pickedObject(items,pick);
  if(!item)throw Error('Missing '+pick.object+' “'+pick.item+'”.');
  const range=item.object==='sheet'&&pick.area?rangeOf(pick.area):item.range;
  const {source,computed}=opened,frame=transformBlock(source,computed,{...item,range},pick.header);
  const s=source.sheets[item.i],[l,t,r,d]=range;
  const hidden=(hiddenAxis(s,'x')||[]).some(x=>x>=l&&x<=r)||
    [...hiddenAxis(s,'y')||[],...computed.filteredRows[item.i]||[]].some(y=>y>=t&&y<=d);
  return {frame,hidden,pending:opened.pending};
}
async function readQueryFile(file,pick,signal){
  if(pick.format==='book'){
    return importWorkbookBlock(await openLinkFile(file,signal),pick);
  }
  if(file.size>transformDataLimit)throw Error('Use up to 16 MiB per text file.');
  const bytes=new Uint8Array(await file.arrayBuffer());
  const enc=bytes[0]===255&&bytes[1]===254?'utf-16le':bytes[0]===254&&bytes[1]===255?'utf-16be':'utf-8';
  const text=new TextDecoder(enc,{fatal:true}).decode(bytes);
  const {frame}=transformFromFile(text,file.name,pick.format==='json'?'json':pick.sep);
  return {frame};
}
function checkFileColumns(columns,expected){
  const actual=new Set(columns.map(s=>s.toUpperCase()));
  const missing=expected.find(s=>!actual.has(s.toUpperCase()));
  if(missing)throw Error('Missing column “'+missing+'”.');
  if(actual.size!==expected.length)throw Error('Extra columns. Allow different columns to include them.');
}
function tagFileFrames(inputs,names){
  const all=new Set(inputs.flatMap(f=>f.columns.map(s=>s.toUpperCase())));
  let label='Source.Name';
  for(let n=2;all.has(label.toUpperCase());n++)label='Source.Name.'+n;
  return inputs.map((frame,i)=>{
    const {cols,rows}=transformShape(frame),cells=[];
    for(let y=0;y<rows;y++){
      cells.push('s'+names[i]);
      for(let x=0;x<cols;x++)cells.push(frame.cells[y*cols+x]);
    }
    return {columns:[label,...frame.columns],cells};
  });
}
async function combineQueryFiles(files,pick,sample,signal,progress=()=>{}){
  checkFileBatch(files);validFilePick(pick);
  const names=[],inputs=[],reports=[];
  let rows=0,units=0;
  const reference=pick.format==='book'&&sample?
    importWorkbookBlock(sample.opened,pick,sample.items):null;
  const check=()=>{if(signal.aborted)throw Error('File import canceled.')};
  for(const [i,file] of files.entries()){
    check();progress(i,file.name);
    let info;
    try{
      info=reference&&sample.file===file?reference:await readQueryFile(file,pick,signal);
      validTransformSource({kind:'file',name:file.name,frame:info.frame});
      const schema=reference?.frame||inputs[0];
      if(schema&&!pick.union)checkFileColumns(info.frame.columns,schema.columns);
    }catch(e){
      check();
      reports.push({name:file.name,error:e.message||String(e)});
      continue;
    }
    check();
    rows+=transformShape(info.frame).rows;
    units+=JSON.stringify(info.frame).length;
    if(rows>50000||units>transformDataLimit)throw Error('Use up to 50,000 data rows and 16 MiB of query data.');
    inputs.push(info.frame);names.push(file.name);
    reports.push({name:file.name,rows:transformShape(info.frame).rows,hidden:info.hidden,pending:info.pending});
  }
  check();
  if(!inputs.length||!pick.skip&&names.length!==files.length)return {reports};
  // The chosen example sets column order independently of file order.
  // A header-only frame lets Blood align the rows without sorting files.
  if(reference&&inputs[0]!==reference.frame){
    inputs.unshift({columns:reference.frame.columns,cells:[]});
  }
  const tagged=pick.origin?tagFileFrames(inputs,inputs.length===names.length?names:['',...names]):inputs;
  const steps=inputs.slice(1).map((_,i)=>transformRecord({op:'append'},i+1));
  const frame=await transformInWorker({inputs:tagged,steps,day_first:false},signal,Date.now()/86400000+25569);
  check();
  const label=names.length===1?names[0]:names.length+' files';
  const name=pick.format==='book'?label+' · '+pick.item:label;
  const source={kind:'file',name,frame,pick};
  validTransform({source,steps:[]});
  return {source,reports};
}
