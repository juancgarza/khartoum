"use strict";
// Read only the column stores selected in Data → Import model tables.
// No connection strings, queries, scripts or provider credentials are copied.
function modelNamedObject(node,collection,name){
  const list=child(node,collection?'Collections':'Members');
  const item=childrenNamed(list,collection?'Collection':'Member').find(n=>child(n,'Name')?.textContent===name);
  return collection?childrenNamed(item,'XMObject'):child(item,'XMObject');
}
function storageProperty(obj,name){
  return child(child(obj,'Properties'),name)?.textContent;
}
function storageNumber(obj,name){
  const v=Number(storageProperty(obj,name));
  storageCheck(Number.isFinite(v));
  return v;
}
function storageSegment(node){
  storageCheck(attr(node,'class')==='XMColumnSegment');
  const records=storageNumber(node,'Records'),sub=modelNamedObject(node,false,'SubSegment');
  const packedCount=sub?storageNumber(sub,'Records'):records;
  storageCheck(Number.isInteger(records)&&records>0&&Number.isInteger(packedCount)&&packedCount>=0&&packedCount<=records);
  const info=modelNamedObject(node,false,'CompressionInfo');
  const hybrid=attr(info,'class').startsWith('XMHybridRLECompressionInfo<');
  const coding=hybrid?modelNamedObject(info,false,'SubCompression'):info;
  const match=/^XMRENoSplitCompressionInfo<(\d+)>$/.exec(attr(coding,'class'));
  if(!match&&packedCount===0&&hybrid)return {width:1,min:0,packedCount,hybrid,records};
  storageCheck(match);
  return {width:+match[1],min:storageNumber(coding,'Min'),packedCount,hybrid,records};
}
function storageDescriptor(node,lookup,attributes){
  const id=attr(node,'name'),a=attributes.get(id);
  if(!a||a.row||a.binary||!validColumnName(a.name))return;
  const stats=modelNamedObject(node,false,'ColumnStats');
  const type=storageNumber(stats,'DBType'),count=storageNumber(stats,'RowCount');
  if(!count||!Number.isInteger(count)||count>1048576||![2,3,4,5,6,7,11,16,17,18,19,20,21,130].includes(type))return;
  const segments=modelNamedObject(node,true,'Segments').map(storageSegment);
  if(!segments.length||segments.reduce((sum,v)=>sum+v.records,0)!==count)return;
  const objects=childrenNamed(child(node,'DataObjects'),'DataObject').map(n=>child(n,'XMObject'));
  const partitions=objects.filter(n=>attr(n,'class')==='XMRawColumnPartitionDataObject');
  if(partitions.length!==1||+storageProperty(partitions[0],'SegmentCount')!==segments.length)return;
  const column=lookup.get(attr(partitions[0],'name'));
  const dict=objects.find(n=>/^XM(?:Hash|Value)DataDictionary<XM_(?:String|Real|Long)>$/.test(attr(n,'class')));
  if(!dict||!column)return;
  const storage=attr(dict,'class');
  const item={name:a.name,count,segments,type,column,hidden:a.hidden,calculated:a.calculated,expression:a.expression,language:a.language,
    label:({130:'Text',6:'Currency',7:'Date',11:'Logical'})[type]||'Number'};
  if(storage.startsWith('XMHash')){
    item.dictionary=lookup.get(attr(dict,'name'));
    if(!item.dictionary)return;
  }else{
    item.base=storageNumber(dict,'BaseId');
    item.scale=storageNumber(dict,'Magnitude');
    if(type===130||!Number.isSafeInteger(item.base)||item.scale<=0)return;
  }
  return item;
}
function savedModel(bytes){
  const files=unpackWorkbook(bytes),wb=xmlPart(files,'xl/workbook.xml');
  const rels=relationships(files,'xl/workbook.xml');
  const modelPart=Array.from(rels.values()).find(rel=>rel.type==='powerPivotData'&&!rel.external);
  if(!modelPart||!files[modelPart.target])throw Error('This workbook has no embedded Excel Data Model.');
  const archive=modelArchive(files[modelPart.target],96*1024*1024);
  const lookup=new Map();
  for(const f of archive.entries)lookup.set(f.name,lookup.has(f.name)?null:f);
  const sheets=new Map(descendants(wb,'modelTable').map(n=>[attr(n,'id'),attr(n,'name')]));
  const metadata=new Map();
  for(const entry of archive.entries){
    if(!/\.dim\.xml$/i.test(entry.name))continue;
    const desc=firstTag(archive.document(entry),'Dimension'),id=child(desc,'ID')?.textContent;
    if(!sheets.has(id))continue;
    const attrs=new Map();
    for(const attr of childrenNamed(child(desc,'Attributes'),'Attribute')){
      const key=child(attr,'ID')?.textContent;
      attrs.set(key,{name:child(attr,'Name')?.textContent||key,row:child(attr,'Type')?.textContent==='RowNumber',
        binary:firstTag(child(attr,'KeyColumns'),'DataType')?.textContent==='Binary',
        hidden:child(attr,'AttributeHierarchyVisible')?.textContent==='false',
        language:+child(desc,'Language')?.textContent||undefined,
        expression:firstTag(child(attr,'KeyColumns'),'Expression')?.textContent,
        calculated:!!firstTag(attr,'Expression')||/^CalculatedColumn\d+/.test(key)});
    }
    metadata.set(id,attrs);
  }
  const tables=[];
  for(const f of archive.entries){
    if(!/\.tbl\.xml$/i.test(f.name)||/^H\$/i.test(f.name))continue;
    const node=archive.document(f),id=attr(node,'name'),name=sheets.get(id);
    if(attr(node,'class')!=='XMSimpleTable'||!name||!metadata.has(id))continue;
    const columns=[];
    let skipped=0;
    for(const raw of modelNamedObject(node,true,'Columns')){
      const attribute=metadata.get(id).get(attr(raw,'name'));
      if(attr(raw,'class')!=='XMRawColumn'||!attribute||attribute.row)continue;
      let descriptor;
      try{descriptor=storageDescriptor(raw,lookup,metadata.get(id))}catch{}
      if(descriptor)columns.push(descriptor);
      else skipped++;
    }
    if(!columns.length)continue;
    storageCheck(columns.every(c=>c.count===columns[0].count)&&!tables.some(t=>t.name===name));
    storageCheck(columns.length<=maxCols);
    tables.push({name,columns,count:columns[0].count,skipped});
  }
  if(!tables.length)throw Error('No supported saved tables were found. Use a workbook with a plain Excel column store.');
  const links=descendants(wb,'modelRelationship').map(n=>({from:attr(n,'fromTable'),field:attr(n,'fromColumn'),
    table:attr(n,'toTable'),key:attr(n,'toColumn')}));
  let commands=[];
  try{commands=modelScripts(null,archive)}catch{}
  const sample=new Map();
  function read(c,count=c.count){
    storageCheck(Number.isInteger(count)&&count>0&&count<=c.count&&count<=blockLimit);
    const cached=sample.get(c);
    if(cached?.length>=count)return cached.slice(0,count);
    const ids=storageIds(archive.read(c.column),c.segments,count);
    const values=c.dictionary?storageDictionary(archive.read(c.dictionary)):null;
    const rows=new Array(count);
    let characters=0;
    for(const [i,id] of ids.entries()){
      if(id===2){rows[i]='';continue}
      storageCheck(id>=3);
      let v=values?values[id-3]:(id+c.base)/c.scale;
      if(c.type===130){
        storageCheck(typeof v==='string');
        rows[i]=excelLiteral(v);
      }else{
        storageCheck(Number.isFinite(v));
        if(c.type===6)v/=10000;
        if(c.type===7&&v>0&&v<61)v-=1;
        rows[i]=c.type===11?v?'TRUE':'FALSE':String(v);
      }
      if((characters+=rows[i].length)>16777216)throw Error('Choose fewer rows for '+c.name+'.');
    }
    if(count<=20)sample.set(c,rows);
    return rows;
  }
  let reports=[];
  try{reports=readModelReports(files,wb,rels)}catch{}
  return {tables,links,commands,read,reports};
}
