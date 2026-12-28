"use strict";
// The workbook contains only table and field names. No source URLs, queries
// or provider credentials. Blood resolves cells and relationships at runtime.
const modelAggregates=[
  ['SUM','Sum'],['AVERAGE','Average'],['COUNTROWS','Count rows'],['COUNT','Count numbers'],
  ['COUNTA','Count nonempty'],['DISTINCTCOUNT','Distinct count'],['MIN','Minimum'],['MAX','Maximum'],
  ['PRODUCT','Product'],['STDEV.S','Standard deviation · sample'],['STDEV.P','Standard deviation · population'],
  ['VAR.S','Variance · sample'],['VAR.P','Variance · population']
];
const modelNamespace='urn:khartoum:worksheet-model:1';
const mdxQuote=text=>'['+text.replaceAll(']',']]')+']';
// Links form a rooted tree. The transaction table is the implicit source
// of a first-level relationship, preserving version-one workbooks.
function modelPath(data,table,source=data.table){
  const result=[];
  while(table!==source){
    const l=data.links.find(l=>l.table===table);
    if(!l||result.length>=data.links.length)return null;
    result.unshift(l);
    table=l.from||data.table;
  }
  return result;
}
function modelBranches(primary,edges){
  const links=[],known=new Set([primary]);
  for(let j=0;j<=links.length&&links.length<64;j++){
    const source=j?links[j-1].table:primary;
    for(const {from,field,table,key} of edges){
      if(from!==source||known.has(table)||links.length>=64)continue;
      links.push({field,table,key,...(from===primary?{}:{from})});known.add(table);
    }
  }
  return links;
}
function checkModel(source){
  const data=source.dataModel;
  if(data==null)return;
  const find=name=>typeof name==='string'&&source.sheets.flatMap(s=>s.tables||[]).find(t=>t.name===name);
  const has=(t,col)=>t&&t.columns.some(c=>c.name===col);
  const fact=find(data.table);
  if(!fact||!Array.isArray(data.links)||data.links.length>64||!Array.isArray(data.measures)||data.measures.length>256)
    throw Error('Select a source table for the workbook model.');
  const used=new Set([fact.name]),names=new Set();
  for(const link of data.links){
    const other=find(link?.table);
    const from=link?.from??data.table;
    if(!used.has(from)||!other||!has(find(from),link.field)||!has(other,link.key))throw Error('Choose both columns of the relationship.');
    if(used.has(other.name))throw Error('Use a lookup table only once in this model.');
    used.add(other.name);
  }
  for(const m of data.measures){
    if(!validColumnName(m?.name)||names.has(m.name.toUpperCase()))throw Error('Give each measure a unique name.');
    names.add(m.name.toUpperCase());
    if(m.op==='FORMULA'){
      if(m.language!=null&&(!Number.isSafeInteger(m.language)||m.language<=0||m.language>65535))throw Error('Invalid language for '+m.name+'.');
      if(m.column!==''||typeof m.formula!=='string'||m.format!=null&&(typeof m.format!=='string'||m.format.length>255))
        throw Error('Check the formula and format of '+m.name+'.');
      continue;
    }
    if(!modelAggregates.some(a=>a[0]===m.op)||(m.op==='COUNTROWS'?m.column!=='':!has(fact,m.column)))
      throw Error('Choose a source field and calculation for each measure.');
  }
  return compileMeasures(data,source.sheets.flatMap(s=>s.tables||[]));
}
function writeModel(files,rels){
  checkModel(book);
  const {table,links,measures}=book.dataModel;
  const part=newDocument('model',modelNamespace),root=part.documentElement;
  root.setAttribute('table',table);
  for(const {field,table,key,from} of links)xmlChild(root,'link',{field,table,key,from});
  for(const {name,column,op,formula,format,language} of measures)xmlChild(root,'measure',{name,column,op,formula,format,language});
  const path='customXml/item1.xml';
  savePart(files,path,part);
  addRelationship({rels},'customXml','../'+path);
}
function readModel(target,files,rels,warnings){
  for(const link of rels.values()){
    if(link.external||link.type!=='customXml'||!files[link.target]||files[link.target].length>2097152)continue;
    try{
      const root=xmlPart(files,link.target).documentElement;
      if(root.namespaceURI!==modelNamespace||root.localName!=='model')continue;
      const records=(tag,keys)=>childrenNamed(root,tag).map(el=>Object.fromEntries(keys.map(key=>[key,attr(el,key)])));
      const dataModel={table:attr(root,'table'),links:records('link',['field','table','key']),measures:records('measure',['name','column','op'])};
      for(const [j,n] of childrenNamed(root,'link').entries())if(attr(n,'from'))dataModel.links[j].from=attr(n,'from');
      for(const [j,n] of childrenNamed(root,'measure').entries())if(dataModel.measures[j].op==='FORMULA'){
        dataModel.measures[j].formula=attr(n,'formula');
        if(attr(n,'language'))dataModel.measures[j].language=+attr(n,'language');
        if(attr(n,'format'))dataModel.measures[j].format=attr(n,'format');
      }
      checkModel({...target,dataModel});
      target.dataModel=dataModel;
      return;
    }catch{
      if(Codec.strFromU8(files[link.target]).includes(modelNamespace))
        warnings.add('The local model no longer matches these tables. Reconnect it in Data → Data model.');
    }
  }
}
function updateModelTable(table,mode,next,heading){
  const d=book.dataModel;
  if(!d)return;
  const base=table.name===d.table;
  const broken=new Set();
  if(!base&&(mode==='remove'||mode==='convert'))broken.add(table.name);
  for(const l of d.links){
    const source=l.from||d.table;
    if(broken.has(source)||mode==='removeColumn'&&
        (source===table.name&&l.field===heading||l.table===table.name&&l.key===heading))broken.add(l.table);
  }
  if(d.measures.some(m=>m.op==='FORMULA')){
    const gone=new Set(mode==='removeColumn'&&base?d.measures.filter(m=>m.column===heading).map(m=>m.name):[]);
    changeMeasureReferences(d,book.sheets.flatMap(s=>s.tables||[]),(r,edit,m)=>{
      if(gone.has(r.measure)||broken.has(r.table)||
        r.table===table.name&&(mode==='removeColumn'&&r.column===heading||!base&&(mode==='convert'||mode==='remove')))
        throw Error('Edit the '+m.name+' measure before removing its source.');
      if(r.table===table.name){
        if(mode==='rename')edit(r.node.table,measureTableToken(next));
        if(mode==='column'&&r.column===heading)edit(r.node.field,measureColumnToken(next));
      }
    });
  }
  if(mode==='convert'||mode==='remove'){
    if(base)delete book.dataModel;
    else d.links=d.links.filter(l=>!broken.has(l.table));
  }else if(mode==='rename'){
    if(base)d.table=next;
    for(const l of d.links){
      if(l.table===table.name)l.table=next;
      if(l.from===table.name)l.from=next;
    }
  }else if(mode==='column'){
    for(const l of d.links){
      if((l.from||d.table)===table.name&&l.field===heading)l.field=next;
      if(l.table===table.name&&l.key===heading)l.key=next;
    }
    if(base)for(const m of d.measures)if(m.column===heading)m.column=next;
  }else if(mode==='removeColumn'){
    d.links=d.links.filter(l=>!broken.has(l.table));
    if(base)d.measures=d.measures.filter(m=>m.column!==heading);
  }
}
// Only visit quoted arguments of cube calls. Captions, free text, member
// keys and other string literals may legitimately contain a table name.
function rewriteCubeArguments(value,table,mode,next,heading){
  if(!['rename','column','measure'].includes(mode)||!/\bCUBE\w+\s*\(/i.test(value))return value;
  const lex=/"(?:[^"]|"")*"|'(?:[^']|'')*'|[\w.]+\s*\(|[(){},]/gu,stack=[];
  let result='',start=0;
  for(const token of value.matchAll(lex)){
    const word=token[0],f=stack.at(-1);
    if(word.endsWith('(')||word==='{'){stack.push({name:word.slice(0,-1).trim().toUpperCase(),index:0});continue}
    if(word===')'||word==='}'){stack.pop();continue}
    if(word===','){if(f)f.index++;continue}
    if(word[0]!=='"'||!f?.name.startsWith('CUBE')||f.name==='CUBESETCOUNT')continue;
    const raw=word.slice(1,-1).replaceAll('""','"');
    let text=raw;
    if(mode==='measure'){
      if(!f.index)f.connection=raw.toUpperCase();
      if(!['THISWORKBOOKDATAMODEL',table.name.toUpperCase()].includes(f.connection))continue;
      if(f.name==='CUBEKPIMEMBER'&&f.index===1&&raw.toUpperCase()===heading.toUpperCase())text=next;
    }
    if(mode==='rename'&&!f.index&&raw.toUpperCase()===table.name.toUpperCase())text=next;
    if((f.index===1&&f.name!=='CUBEKPIMEMBER')||(f.index===4&&f.name==='CUBESET')||(f.index>0&&f.name==='CUBEVALUE')){
      text=raw.replace(/(\[(?:[^\]]|\]\])*\])\.(\[(?:[^\]]|\]\])*\])(?:\.(\[(?:[^\]]|\]\])*\]))?/gu,(match,a,b,c)=>{
        if(mode==='measure')return a.toUpperCase()==='[MEASURES]'&&b.toUpperCase()===mdxQuote(heading).toUpperCase()?
          a+'.'+mdxQuote(next)+(c?'.'+c:''):match;
        if(a.toUpperCase()!==mdxQuote(table.name).toUpperCase())return match;
        if(mode==='rename')return mdxQuote(next)+match.slice(a.length);
        if(b.toUpperCase()!==mdxQuote(heading).toUpperCase())return match;
        return a+'.'+mdxQuote(next)+(c?'.'+(c.toUpperCase()===b.toUpperCase()?mdxQuote(next):c):'');
      });
    }
    if(raw!==text){result+=value.slice(start,token.index)+excelString(text);start=token.index+word.length}
  }
  return result+value.slice(start);
}
