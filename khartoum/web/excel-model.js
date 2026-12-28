"use strict";
// Plain XPRESS blocks for worksheet-linked Spreadsheet Data Models.
// MS-XCA §2.4 and MS-XLDM §2.1. Opening a workbook reads only the model
// metadata. The separate table importer requests specific saved columns.
function modelStream(bytes,size){
  function check(ok){if(!ok)throw Error('Invalid model stream.')}
  check(Number.isSafeInteger(size)&&size>0&&size<=8388608);
  const out=new Uint8Array(size),data=new DataView(bytes.buffer,bytes.byteOffset,bytes.length);
  let offset=0,cursor=0;
  while(offset<bytes.length){
    const count=data.getUint16(offset,true),length=data.getUint16(offset+2,true);
    offset+=4;
    const start=cursor,limit=start+count,stop=offset+length;
    check(count>0&&count<=4096&&limit<=size&&length>0&&length<=count&&stop<=bytes.length);
    if(count===length){
      out.set(bytes.subarray(offset,stop),cursor);
      offset=stop;cursor=limit;continue;
    }
    let mask=0,flags,high;
    function byte(){check(offset<stop);return bytes[offset++]}
    function word(){check(offset+2<=stop);offset+=2;return data.getUint16(offset-2,true)}
    while(cursor<limit){
      if(!mask){check(offset+4<=stop);flags=data.getUint32(offset,true);offset+=4;mask=0x80000000}
      const ref=flags&mask;mask>>>=1;
      if(!ref){out[cursor++]=byte();continue}
      const pair=word(),distance=(pair>>>3)+1;
      let repeat=pair&7;
      if(repeat===7){
        let more;
        if(high===undefined){const extension=byte();more=extension&15;high=extension>>>4}
        else {more=high;high=undefined}
        repeat+=more;
        if(more===15){
          const extra=byte();
          if(extra===255){repeat=word();check(repeat>=22)}
          else repeat+=extra;
        }
      }
      repeat+=3;
      check(cursor-distance>=start&&cursor+repeat<=limit);
      while(repeat--){out[cursor]=out[cursor-distance];cursor++}
    }
    check(offset===stop||offset+4===stop&&data.getUint32(offset,true)===0xffffffff);
    offset=stop;
  }
  check(cursor===size);
  return out;
}

// Validate MS-XLDM file markers before decoding the log or script stream.
function modelPayload(bytes){
  if(bytes.length<4)throw Error('Missing end marker.');
  const data=bytes.subarray(0,-4);
  let crc=-1;
  for(const b of data){
    crc^=b<<24;
    for(let bit=0;bit<8;bit++)crc=crc<<1^(crc<0?0x04c11db7:0);
  }
  const expected=new DataView(bytes.buffer,bytes.byteOffset+data.length,4).getInt32(0,true);
  if(~crc!==expected)throw Error('Damaged model stream.');
  return data;
}
function modelArchive(bytes,limit=8388608){
  const utf16=new TextDecoder('utf-16le',{fatal:true});
  const invalid=()=>{throw Error('Unsupported Excel data model.')};
  function xml(text){
    if(/<!DOCTYPE|<!ENTITY/i.test(text))invalid();
    const doc=new DOMParser().parseFromString(text,'application/xml');
    if(firstTag(doc,'parsererror'))invalid();
    return doc.documentElement;
  }
  const get=(node,key)=>child(node,key)?.textContent;
  function num(node,key){
    const n=Number(get(node,key));
    if(!Number.isSafeInteger(n)||n<=0)invalid();
    return n;
  }
  if(bytes.length<4096||utf16.decode(bytes.subarray(0,72))!=='STREAM_STORAGE_SIGNATURE_)!@#$%^&*(')invalid();
  const header=xml(utf16.decode(bytes.subarray(72,4096)).replace(/\0+$/,''));
  if(header.localName!=='BackupLog'||get(header,'EncryptionFlag')!=='false'||get(header,'ErrorCode')!=='true')invalid();
  const start=num(header,'m_cbOffsetHeader'),size=num(header,'DataSize');
  if(start<4096||start+size>bytes.length||size>8388608)invalid();
  const directory=xml(utf16.decode(bytes.subarray(start,start+size)));
  if(directory.localName!=='VirtualDirectory'||directory.childElementCount>32768)invalid();
  const paths=new Map();
  for(const entry of childrenNamed(directory,'BackupFile')){
    if(get(entry,'Delete')==='true')continue;
    const offset=num(entry,'m_cbOffsetHeader'),end=offset+num(entry,'Size');
    const path=get(entry,'Path');
    if(!path||paths.has(path)||offset<4096||end>start)invalid();
    paths.set(path,bytes.subarray(offset,end));
  }
  const log=paths.get('LOG');
  if(!log||log.length>8388608)invalid();
  const index=xml(utf16.decode(modelPayload(log)));
  if(index.localName!=='BackupLog')invalid();
  const entries=[];
  const compressed=get(header,'ApplyCompression')==='true';
  for(const entry of descendants(index,'BackupFile')){
    const path=get(entry,'Path')?.split(/[\\/]/).at(-1);
    if(!path||!/(?:\.(?:dim|scr|tbl)\.xml|\.idf|\.dictionary)$/i.test(path))continue;
    const key=get(entry,'StoragePath');
    entries.push({name:path,key,entry});
  }
  function read(record){
    if(!record||!paths.has(record.key))invalid();
    const length=num(record.entry,'Size');
    if(length>8388608||(limit-=length)<0)invalid();
    const data=modelPayload(paths.get(record.key));
    if(!compressed&&length!==data.length)invalid();
    return compressed?modelStream(data,length):data;
  }
  function document(record){
    return xml(new TextDecoder('utf-8',{fatal:true}).decode(read(record)));
  }
  return {entries,read,document};
}
function modelScripts(bytes,archive=modelArchive(bytes)){
  const statements=[];
  for(const entry of archive.entries){
    if(!/\.scr\.xml$/i.test(entry.name))continue;
    const obj=archive.document(entry);
    for(const script of descendants(obj,'MdxScript'))for(const cmd of descendants(script,'Command')){
      const body=child(cmd,'Text')?.textContent;
      if(body&&body.length<=1048576)statements.push(body);
    }
  }
  return statements;
}

// Accept a deliberately small DAX grammar. No formula text from the model
// becomes worksheet input. Reducers operate only on verified local columns.
function localMeasures(commands,tables,links=[],target=null,stored=[]){
  const converted=new Set();
  const result=[],facts=new Set(),names=new Set(),candidates=[];
  let skipped=0;
  const tableName=token=>token.startsWith("'")?token.slice(1,-1).replaceAll("''","'"):token;
  const fieldName=token=>token.slice(1,-1).replaceAll(']]',']');
  const lookup=name=>tables.get(name.toUpperCase());
  for(const command of commands){
    for(const line of command.replace(/^[ \t]*--[^\r\n]*/gm,'').split(';')){
      if(!/\bCREATE\s+MEASURE\b/i.test(line))continue;
      const statement=/^\s*CREATE\s+MEASURE\s+(?:\[Model\]\.)?('(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)\s*(\[(?:[^\]]|\]\])+\])\s*=\s*([\s\S]+?)\s*$/iu.exec(line);
      if(!statement||candidates.length>=256){skipped++;continue}
      const [,base,label,formula]=statement,name=fieldName(label);
      const home=lookup(tableName(base));
      if(!home||target&&home.name!==target&&!links.some(l=>l.table===home.name)||!validColumnName(name)||names.has(name.toUpperCase())){skipped++;continue}
      const call=/^([A-Za-z.]+)\s*\(\s*('(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)?\s*(\[(?:[^\]]|\]\])+\])?\s*\)$/u.exec(formula);
      const op=call?.[1].toUpperCase(),table=call?.[2]?lookup(tableName(call[2])):home;
      const column=call?.[3]?table?.columns.find(c=>c.name.toUpperCase()===fieldName(call[3]).toUpperCase())?.name:'';
      // Some saved reports predate a move from a numeric calculated
      // column to FORMAT(...). SUM of the resulting strings would silently
      // lose every amount. Recover the numeric calculation, subject to the
      // usual closed iterator grammar and a visible import notice.
      const raw=call?.[3]&&table===home&&(!target||home.name===target)&&stored.find(c=>c.name.toUpperCase()===fieldName(call[3]).toUpperCase());
      const aggregate=raw?.type===130&&['SUM','AVERAGE','MIN','MAX','PRODUCT'].includes(op);
      let metric;
      if(aggregate){
        const match=/^\s*FORMAT\s*\(\s*([\s\S]+),\s*"([£$€¥#0,.\-% ]{1,100})"\s*\)\s*$/i.exec(raw.expression||'');
        if(!match||!/[#0]/.test(match[2])){skipped++;continue}
        metric={name,op:'FORMULA',column:'',formula:op+'X('+measureTableToken(home.name)+','+match[1]+')',format:match[2]};
        converted.add(name);
      }else if(table&&table===home&&(!target||home.name===target)&&modelAggregates.some(([k])=>k===op)&&(op==='COUNTROWS'?!call[3]:!!column)){
        metric={name,op,column};
      }else{
        try{parseMeasure(formula)}catch{skipped++;continue}
        metric={name,op:'FORMULA',column:'',formula};
        if(target&&home.name!==target&&call&&!call[2]&&column)
          metric.formula=op+'('+measureTableToken(home.name)+measureColumnToken(column)+')';
        if(stored[0]?.language&&/\bFORMAT\s*\(/iu.test(formula))metric.language=stored[0].language;
      }
      names.add(name.toUpperCase());
      candidates.push({metric,table:target||home.name});
    }
  }
  const all=[...tables.values()];
  for(const {metric,table} of candidates){
    if(metric.op==='FORMULA'){
      const measures=candidates.filter(c=>c.table===table).map(c=>c.metric);
      try{compileMeasures({measures,links,table},all,[metric])}
      catch{skipped++;continue}
    }
    result.push(metric);facts.add(table);
  }
  return {result,facts,skipped,converted:result.filter(m=>converted.has(m.name)).map(m=>m.name)};
}
function readPowerPivot(next,files,wb,rels,warnings){
  const entry=Array.from(rels.values()).find(r=>!r.external&&r.type==='powerPivotData');
  if(!entry||next.dataModel)return;
  try{
    const connection=Array.from(rels.values()).find(r=>!r.external&&r.type==='connections');
    if(!connection||!files[entry.target])throw Error();
    const connections=xmlPart(files,connection.target);
    const ranges=new Map(descendants(connections,'connection').filter(c=>attr(c,'type')==='102').map(c=>[attr(c,'name'),attr(firstTag(c,'rangePr'),'sourceName')]));
    const aliases=new Map(descendants(wb,'definedName').map(el=>[attr(el,'name'),el.textContent]));
    const tables=new Map();
    for(const node of descendants(wb,'modelTable')){
      const name=attr(node,'name'),alias=ranges.get(attr(node,'connection'));
      const local=tableByName(name,next)?.table;
      if(!local||!alias||![name,name+'[]',name+'[#All]'].some(t=>t.toUpperCase()===(aliases.get(alias)||alias).toUpperCase()))continue;
      tables.set(name.toUpperCase(),local);
    }
    if(!tables.size)throw Error();
    const links=[];
    for(const edge of descendants(wb,'modelRelationship')){
      const from=tables.get(attr(edge,'fromTable').toUpperCase()),to=tables.get(attr(edge,'toTable').toUpperCase());
      if(!from||!to)throw Error();
      links.push({field:attr(edge,'fromColumn'),table:to.name,key:attr(edge,'toColumn')});
    }
    const {result,facts,skipped}=localMeasures(modelScripts(files[entry.target]),tables,links);
    for(const edge of descendants(wb,'modelRelationship'))facts.add(tables.get(attr(edge,'fromTable').toUpperCase()).name);
    if(!facts.size&&tables.size===1)facts.add([...tables.values()][0].name);
    if(facts.size!==1||!result.length)throw Error();
    const dataModel={table:[...facts][0],links,measures:result};
    checkModel({...next,dataModel});
    next.dataModel=dataModel;
    // WorksheetConnection names are Excel's internal aliases, not user
    // formulas. The local model now owns the table names.
    next.names=next.names.filter(n=>!n.name.startsWith('_xlcn.')||![...ranges.values()].includes(n.name));
    warnings.add('Power Pivot storage. Supported measures now use local tables.');
    if(skipped)warnings.add(skipped+' unsupported DAX measure(s)');
  }catch{
    warnings.add('Power Pivot model. Use Data → Import model tables for saved columns.');
  }
}
