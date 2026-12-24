"use strict";
// The browser owns editable text, rendering and history. Blood resolves names,
// references, formulas and spills for the entire workbook in one Wasm call.
// These addresses and field escapes match ../workbook.blood.
const tabStride = 16384 * 1048576;
function cellKey(row,column){return (row-1)*16384+column-1}
function packField(text){return text.replaceAll('\x01','\x01e').replaceAll('\n','\x01n').replaceAll('\0','\x010')}
function unpackField(text){return text.replace(/\x01([en0])/g,(_,code)=>code==='e'?'\x01':code==='n'?'\n':'\0')}

function runBloodWorkbook(runtime,input,now) {
  const bytes=new TextEncoder().encode(input);
  let cap=Math.max(4096,bytes.length*2);
  for(;;){
    const size=bytes.length+cap;
    if(size>0x7fffffff)throw Error('Workbook exceeds available memory');
    const start=runtime.blood_alloc(size,16)>>>0;
    if(!start)throw Error('Worksheet too large');
    try{
      new Uint8Array(runtime.memory.buffer,start,bytes.length).set(bytes);
      const out=start+bytes.length;
      const length=runtime.calculate_workbook(start,bytes.length,now,out,cap)>>>0;
      if(length>cap){cap=length;continue}
      // Calculation may grow memory, detaching the input view.
      const result=new TextDecoder().decode(new Uint8Array(runtime.memory.buffer,out,length));
      if(result.startsWith('\x01'))throw Error(result.slice(1));
      return result;
    }finally{runtime.blood_free(start,size)}
  }
}

function supportedFunctions(runtime){
  const size=runtime.supported_functions(0,0)>>>0;
  const ptr=runtime.blood_alloc(size,16)>>>0;
  if(!ptr)throw Error('Could not read the Blood function list');
  try{
    runtime.supported_functions(ptr,size);
    return new Set(new TextDecoder().decode(new Uint8Array(runtime.memory.buffer,ptr,size)).trim().split('\n'));
  }finally{runtime.blood_free(ptr,size)}
}

function* bloodResults(output){
  for(let start=0;start<output.length;){
    const end=output.indexOf('\n',start);
    const a=output.indexOf('\t',start),b=output.indexOf('\t',a+1),
      c=output.indexOf('\t',b+1),d=output.indexOf('\t',c+1);
    if(a<start||b<=a||c<=b||d<=c||end<=d)throw Error('Invalid Blood workbook result');
    yield {id:+output.slice(start,a),type:+output.slice(a+1,b),width:+output.slice(b+1,c),
      height:+output.slice(c+1,d),text:unpackField(output.slice(d+1,end))};
    start=end+1;
  }
}

// These are presentation defaults. Arithmetic and comparisons always use
// Blood's unrounded, typed value, even when a cell displays a date or amount.
function defaultDisplay(raw,value){
  const general=value.length>15&&!Number.isInteger(+value)?String(Number(Number(value).toPrecision(15))):value;
  if(!raw)return general;
  const match=/^=\s*([A-Z.]+)\s*\(/i.exec(raw),op=match?.[1].toUpperCase();
  if(/^(DATE|DATEVALUE|EDATE|EOMONTH|TODAY|WORKDAY|WORKDAY\.INTL)$/.test(op)||/^\d{1,4}[-/]\d{1,2}[-/]\d{1,4}$/.test(raw))return Codec.SSF.format('m/d/yyyy',+value);
  if(op==='NOW')return Codec.SSF.format('m/d/yyyy h:mm',+value);
  if(op==='TIME'||op==='TIMEVALUE'||/^\d\d?:\d\d/.test(raw))return Codec.SSF.format('h:mm:ss',+value);
  if(/^(PMT|PPMT|IPMT|PV|FV|NPV|XNPV|CUMIPMT|CUMPRINC)$/.test(op)||/^-?\$/.test(raw))return (+value).toLocaleString('en-US',{style:'currency',currency:'USD'});
  if(!raw.startsWith('=')&&raw.endsWith('%'))return raw;
  return general;
}

class BloodWorkbook {
  constructor(tabs){
    this.tabs=tabs.slice();
    this.inputs=tabs.map(()=>new Map());
    this.names=[];
    this.results=[];
  }
  setUserInput(tab,row,column,text){
    const key=cellKey(row,column);
    if(!text)this.inputs[tab].delete(key);
    else this.inputs[tab].set(key,text);
  }
  getCellContent(tab,row,column){return this.inputs[tab].get(cellKey(row,column))??''}
  getCell(tab,row,column){return this.results[tab]?.cells.get(cellKey(row,column))}
  getCellType(tab,row,column){return this.getCell(tab,row,column)?.type??0}
  getFormattedCellValue(tab,row,column){return this.getCell(tab,row,column)?.formatted??''}
  getCellArrayStructure(tab,row,column){return this.getCell(tab,row,column)?.array??'SingleCell'}
  getColumnsWithData(tab,row){return this.results[tab].rows.get(row)??[]}
  getRowsWithData(tab,column){return this.results[tab].columns.get(column)??[]}
  getDefinedNameList(){return this.names.map(n=>({...n}))}
  isValidDefinedName(name,scope,formula,except=null){
    if(!/^[a-z_][\w.]{0,254}$/i.test(name)||/^(true|false|r|c|r\d+c\d+)$/i.test(name)||isA1Address(name))throw Error('Choose a name that is not a cell address.');
    if(scope!=null&&!this.tabs[scope])throw Error('Missing worksheet for '+name);
    if(!formula?.trim())throw Error('Enter a formula for '+name);
    if(this.names.some(n=>n!==except&&n.name.toUpperCase()===name.toUpperCase()&&n.scope===(scope??null)))throw Error('Name already exists: '+name);
  }
  newDefinedName(name,scope,formula){
    this.isValidDefinedName(name,scope,formula);
    this.names.push({name,scope:scope??null,formula:formula.replace(/^=/,'')});
  }
  updateDefinedName(old,oldScope,name,scope,formula){
    const n=this.names.find(n=>n.name===old&&n.scope===(oldScope??null));
    if(!n)throw Error('Unknown name '+old);
    this.isValidDefinedName(name,scope,formula,n);
    if(name!==old)this.rewrite((v,i)=>rewriteNamedReference(v,old,name,oldScope,i));
    Object.assign(n,{name,scope:scope??null,formula:formula.replace(/^=/,'')});
  }
  rewrite(transform){
    this.names.forEach(n=>{n.formula=transform('='+n.formula,n.scope).slice(1)});
    this.inputs.forEach((cells,i)=>{
      for(const [key,raw] of cells)if(raw.startsWith('='))cells.set(key,transform(raw,i,key));
    });
  }
  renameSheet(index,name){
    const old=this.tabs[index];
    this.rewrite(v=>renameReferences(v,old,name));
    this.tabs[index]=name;
  }
  deleteSheet(index){
    this.rewrite(v=>renameReferences(v,this.tabs[index],null));
    this.tabs.splice(index,1);
    this.inputs.splice(index,1);
    this.names=this.names.filter(n=>n.scope!==index);
    for(const n of this.names)if(n.scope>index)n.scope--;
  }
  header(){
    const lines=this.tabs.map(name=>'T\t'+packField(name));
    for(const {scope,name,formula} of this.names)lines.push('N'+(scope??128)+'\t'+name+'\t'+packField(formula));
    return lines;
  }
  evaluateEdits(index,delta){
    if((this.dependencies||this.numeric)&&delta.every(([, ,before,after])=>before!==''&&after!==''&&!/^[=@+]/.test(before)&&!/^[=@+]/.test(after))){
      const ids=delta.map(([x,y])=>index*tabStride+cellKey(y+1,x+1));
      if(this.numeric?editNumeric(this,ids):applyBloodPatch(this,ids))return;
    }
    this.evaluate();
  }
  evaluate(){
    this.numeric=null;
    if(prepareNumeric(this))return;
    const lines=this.header();
    let dependencies=new DependencyIndex();
    lines.push('P\t1');
    this.inputs.forEach((cells,i)=>{
      for(const [key,v] of cells)lines.push((i*tabStride+key)+'\t'+packField(v));
    });
    const {checks,states}=conditionQueries(book.sheets,lines,this.inputs);
    const output=runBloodWorkbook(engine,lines.join('\n'),Date.now()/86400000+25569);
    const results=this.tabs.map(()=>({cells:new Map(),rows:new Map(),columns:new Map()}));
    let anchor;
    for(const {id,type,width,height,text} of bloodResults(output)){
      if(type===21){dependencies=null;continue}
      if(type===20){dependencies?.add(id,width,height);continue}
      if(id>=256*tabStride){
        const {enabled,key}=checks[id-256*tabStride];
        if((type===4&&text==='TRUE')||(type===1&&+text!==0))enabled.add(key);
        continue;
      }
      if(id>=128*tabStride){
        const cell=results[Math.floor(id/tabStride)-128].cells.get(id%tabStride);
        if(cell)cell.link=text.startsWith('#')?{type:'Internal',location:text.slice(1)}:{type:'External',target:text};
        continue;
      }
      const tab=Math.floor(id/tabStride),key=id%tabStride,y=Math.floor(key/16384)+1,x=key%16384+1;
      const {cells,rows,columns}=results[tab];
      const raw=this.inputs[tab].get(key);
      let array;
      if(width>1||height>1){
        anchor=[y,x];
        array={DynamicAnchor:[width,height]};
      }else if(width===0)array={DynamicChild:anchor};
      cells.set(key,{type,text,array,formatted:type===1?defaultDisplay(raw,text):text});
      if(!rows.has(y))rows.set(y,[]);
      if(!columns.has(x))columns.set(x,[]);
      rows.get(y).push(x);
      columns.get(x).push(y);
    }
    for(const {rows,columns} of results){
      for(const group of [rows,columns])for(const values of group.values())values.sort((a,b)=>a-b);
    }
    this.dependencies=checks.length?null:dependencies;
    this.conditions=states;
    this.ruleStats=new Map();
    this.results=results;
  }
}
