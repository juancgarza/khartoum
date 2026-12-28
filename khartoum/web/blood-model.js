"use strict";
// The browser owns editable text, rendering and history. Blood resolves names,
// references, formulas and spills for the entire workbook in one Wasm call.
// These addresses and field escapes match ../workbook.blood.
const tabStride = 16384 * 1048576;
// This layout matches MAX_TABS and BAND_BASE in the Blood evaluator.
// Each tab has an untruncated 34-bit address. Links and probe results
// use disjoint blocks above the largest possible cell identifier.
const maxSheets=1024;
const linkBase=maxSheets*tabStride,probeBase=2*linkBase;
function cellKey(row,column){return (row-1)*16384+column-1}
function packField(text){return text.replaceAll('\x01','\x01e').replaceAll('\n','\x01n').replaceAll('\0','\x010')}
// Unicode-mode regexes match isolated UTF-16 units and leave valid pairs
// alone. Escape the control byte first to keep literal tags unambiguous.
function packCellText(text){
  return packField(text).replace(/[\ud800-\udfff]/gu,c=>'\x01u'+c.charCodeAt(0));
}
function unpackField(text){
  return text.replace(/\x01([en0]|u(\d{5}))/g,(_,code,unit)=>
    unit?String.fromCharCode(+unit):code==='e'?'\x01':code==='n'?'\n':'\0');
}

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
// Blood's typed value, including workbook-level precision when selected.
// Conversion to an absolute calendar is confined to date consumers.
// Values passed between cells and written to XLSX keep the workbook epoch.
function excelOffset(date1904=book?.date1904){return date1904?1462:0}
// Number masks are evaluated in Blood, with the same decimal and
// calendar rules as TEXT. Remember only a bounded set of rendered values
// per workbook. A mask, language or epoch change gets a different key.
const numberFormats=new WeakMap();
const formatEncoder=new TextEncoder(),formatDecoder=new TextDecoder('utf-8',{ignoreBOM:true});
function bloodFormat(mask,value,mode){
  if(typeof mask!=='string'||!Number.isFinite(value)||mask.length>1024)return;
  const language=book?.calendarLanguage||'en';
  let cache=book&&numberFormats.get(book);
  if(!cache){
    cache=new Map();
    if(book)numberFormats.set(book,cache);
  }
  const key=mode+language+'\t'+mask;
  let entry=cache.get(key);
  if(!entry){
    if(cache.size>=64)cache.delete(cache.keys().next().value);
    entry={bytes:formatEncoder.encode(language+mask),shown:new Map()};
    cache.set(key,entry);
  }
  const {bytes,shown}=entry;
  if(shown.has(value))return shown.get(value);
  let cap=128;
  for(;;){
    const size=bytes.length+cap;
    const ptr=engine.blood_alloc(size,16)>>>0;
    if(!ptr)throw Error('No memory for this number format.');
    try{
      new Uint8Array(engine.memory.buffer,ptr,bytes.length).set(bytes);
      const out=ptr+bytes.length;
      const length=engine.format_number(ptr,bytes.length,value,mode,out,cap)>>>0;
      if(length===0xffffffff)return;
      if(length>cap){cap=length;continue}
      const color=new Uint8Array(engine.memory.buffer,out,1)[0];
      const text=formatDecoder.decode(new Uint8Array(engine.memory.buffer,out+1,length-1));
      const result={text,color};
      if(text.length<=256||mode===2){
        if(shown.size>=128)shown.delete(shown.keys().next().value);
        shown.set(value,result);
      }
      return result;
    }finally{engine.blood_free(ptr,size)}
  }
}
function worksheetNumber(mask,value,date1904=book?.date1904){
  const blood=bloodFormat(mask,value,date1904?1:0);
  if(blood)return blood.text;
  // Retain the importer's compatibility fallback for unsupported masks.
  // SSF interprets a bare dot in a date as a fraction of a second.
  // A dot next to a day/month/year is punctuation. Keep the XLSX
  // mask unchanged and leave time fractions such as ss.000 alone.
  if(/[dmy]\.|\.[dmy]/i.test(mask)&&Codec.SSF.is_date(mask)){
    mask=mask.replace(/"[^"]*"|\\.|\[[^\]]*\]|(?<=[dmy])\.|\.(?=[dmy])/gi,v=>v==='.'?'"."':v);
  }
  if(date1904&&value<0&&Codec.SSF.is_date(mask)){
    const sections=mask.split(';');
    if(sections.length>1)return Codec.SSF.format(sections[1],-value,{date1904:true});
    if(!/[dy]/i.test(mask))return '-'+Codec.SSF.format(mask,-value,{date1904:true});
  }
  return Codec.SSF.format(mask,value,{date1904:!!date1904});
}
function worksheetCalendar(n,date1904=book?.date1904){
  if(n<0||n>=2958466-excelOffset(date1904))return null;
  return Codec.SSF.parse_date_code(n,{date1904:!!date1904});
}
function defaultDisplay(raw,value,date1904=false){
  const general=value.length>15&&!Number.isInteger(+value)?String(Number(Number(value).toPrecision(15))):value;
  if(!raw)return general;
  const match=/^=\s*([A-Z.]+)\s*\(/i.exec(raw),op=match?.[1].toUpperCase();
  if(/^(DATE|DATEVALUE|EDATE|EOMONTH|TODAY|WORKDAY|WORKDAY\.INTL)$/.test(op)||/^\d{1,4}[-/]\d{1,2}[-/]\d{1,4}$/.test(raw))return worksheetNumber('m/d/yyyy',+value,date1904);
  if(op==='NOW')return worksheetNumber('m/d/yyyy h:mm',+value,date1904);
  if(op==='TIME'||op==='TIMEVALUE'||/^\d\d?:\d\d/.test(raw))return worksheetNumber('h:mm:ss',+value,date1904);
  if(/^(PMT|PPMT|IPMT|PV|FV|NPV|XNPV|CUMIPMT|CUMPRINC)$/.test(op)||/^-?\$/.test(raw))return (+value).toLocaleString('en-US',{style:'currency',currency:'USD'});
  if(!raw.startsWith('=')&&raw.endsWith('%'))return raw;
  return general;
}

// Read number formats only for formulas that can capture them in a field.
// Normal workbooks don't have to serialize their styles on every edit.
const capturesFormat=/(?:\bCELL\s*\(|\bFORMULATEXT\s*\(|\bENTITY\s*\(|\.SetFields\s*\(|\[#Entities\])/i;
function preferredNumber(text,detail,fallback=text,date1904=book?.date1904){
  if(!detail?.formatted)return fallback;
  if(detail.format==='')return '';
  try{return worksheetNumber(detail.format,+text,date1904)}catch{return fallback}
}
class BloodWorkbook {
  constructor(tabs){
    this.tabs=tabs.slice();
    this.dateOrder='MDY';this.date1904=false;this.compatibilityVersion=2;
    this.calendarLanguage='en';this.region='en-US';
    this.systemLanguage=globalThis.navigator?.language?.toLowerCase().split('-')[0]||'en';
    this.iterationSeeds=[];
    this.calculationMode='auto';
    this.precisionAsDisplayed=false;
    this.tables=tabs.map(()=>[]);
    this.merges=tabs.map(()=>[]);
    this.whatIf=tabs.map(()=>[]);
    this.hiddenRows=tabs.map(()=>[]);
    this.filteredRows=tabs.map(()=>new Set());
    this.inputs=tabs.map(()=>new Map());
    this.arrayTargets=tabs.map(()=>new Map());
    this.names=[];
    this.results=[];
    this.fieldSources=new Set();
  }
  setUserInput(tab,row,column,text){
    this.probeColumns=null;
    const key=cellKey(row,column);
    if(text?.startsWith('=')&&capturesFormat.test(text))this.fieldSources.add(tab*tabStride+key);
    else if(this.fieldSources.size)this.fieldSources.delete(tab*tabStride+key);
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
    if(typeof name!=='string'||!/^[\p{L}_\\][\p{L}\p{M}\p{N}_.]{0,254}$/u.test(name)||/^(true|false|r|c|r\d+c\d+)$/i.test(name)||isA1Address(name))throw Error('Choose a name that is not a cell address.');
    if(this.tables.some(list=>list.some(t=>t.name.toUpperCase()===name.toUpperCase())))throw Error('A table already uses that name.');
    if(scope!=null&&!this.tabs[scope])throw Error('Missing worksheet for '+name);
    if(!formula?.trim())throw Error('Enter a formula for '+name);
    if(this.names.some(n=>n!==except&&n.name.toUpperCase()===name.toUpperCase()&&n.scope===(scope??null)))throw Error('Name already exists: '+name);
  }
  newDefinedName(name,scope,formula,hidden=false,comment=''){
    this.isValidDefinedName(name,scope,formula);
    this.names.push({name,scope:scope??null,formula:formula.replace(/^=/,''),...hidden?{hidden:true}:{},...comment?{comment}:{}});
  }
  updateDefinedName(old,oldScope,name,scope,formula,comment=''){
    const n=this.names.find(n=>n.name===old&&n.scope===(oldScope??null));
    if(!n)throw Error('Unknown name '+old);
    this.isValidDefinedName(name,scope,formula,n);
    if(name!==old){
      if(name.toUpperCase()!==old.toUpperCase())delete n.databaseBuiltin;
      const rewrite=(v,i)=>rewriteNamedReference(v,old,name,oldScope,i,this);
      this.rewrite(rewrite);
      formula=rewrite('='+formula.replace(/^=/,''),oldScope).slice(1);
    }
    Object.assign(n,{name,scope:scope??null,formula:formula.replace(/^=/,'')});
    if(comment)n.comment=comment;else delete n.comment;
  }
  rewrite(transform){
    this.rewriteAuxiliary?.(transform);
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
    this.rewrite(v=>renameReferences(v,this.tabs[index],null,this.tabs));
    this.tabs.splice(index,1);
    this.inputs.splice(index,1);
    this.arrayTargets.splice(index,1);
    this.merges.splice(index,1);
    this.pivots?.splice(index,1);this.layouts?.splice(index,1);
    this.whatIf.splice(index,1);
    this.pictures?.splice(index,1);this.readings?.splice(index,1);this.styles?.splice(index,1);
    this.tables.splice(index,1);this.hiddenRows.splice(index,1);this.filteredRows.splice(index,1);
    this.names=this.names.filter(n=>n.scope!==index);
    for(const n of this.names)if(n.scope>index)n.scope--;
  }
  get capturesFormats(){
    return this.fieldSources.size>0||this.names.some(n=>capturesFormat.test(n.formula));
  }
  get readsFormats(){return this.precisionAsDisplayed||this.capturesFormats}
  header(){
    const lines=this.tabs.map(name=>'T\t'+packField(name));
    for(const [i,ranges] of this.merges.entries()){
      for(const [l,t,r,d] of ranges){
        if(l===r&&t===d)continue;
        lines.push('ZM'+(i*tabStride+cellKey(t+1,l+1))+'\t'+(i*tabStride+cellKey(d+1,r+1)));
      }
    }
    for(const [i,targets] of this.arrayTargets.entries()){
      for(const [key,[w,h]] of targets)lines.push('ZX'+(i*tabStride+key)+'\t'+w+'\t'+h);
    }
    if(this.systemLanguage!=='en'&&/^[a-z]{2,8}$/.test(this.systemLanguage))lines.push('ZL\t'+this.systemLanguage);
    for(const row of this.savedPrices||[])lines.push('ZH\t'+packField(JSON.stringify(row)));
    for(const {path,encoding,text} of this.textFiles||[])lines.push('ZF\t'+packField(JSON.stringify({path,encoding,text})));
    for(const {request,text,failed} of this.responses||[])lines.push((failed?'Z-':'Z')+'\t'+packField(JSON.stringify({request,text})));
    for(const {key,source} of this.imageSources||[])lines.push('J'+key+'\t'+packField(source));
    if(this.iteration){
      lines.push('E\t'+this.iteration.count+'\t'+this.iteration.delta);
      this.iterationSeeds.forEach((seeds,i)=>{
        for(const [key,type,text] of seeds||[])if(this.inputs[i].get(key)?.startsWith('='))
          lines.push('E'+(i*tabStride+key)+'\t'+type+'\t'+packCellText(text));
      });
    }
    if(this.dateOrder==='DMY')lines.push('D\tDMY');
    if(this.date1904)lines.push('D4\t1904');
    if(this.compatibilityVersion===1)lines.push('ZV\t1');
    if(this.calendarLanguage!=='en')lines.push('L\t'+this.calendarLanguage);
    if(this.region!=='en-US')lines.push('LR\t'+this.region);
    if(this.precisionAsDisplayed)lines.push('ZQ\t1');
    for(let i=0;i<this.tabs.length;i++){
      if(this.layouts?.[i])cellInfoRecords(lines,this,i);
      if(this.styles?.[i]&&this.readsFormats){
        const layout=this.layouts?.[i];
        const bands=this.precisionAsDisplayed&&layout&&displayPrecisionBands(lines,i,layout);
        if(this.capturesFormats&&(layout?.rowStyles||layout?.columnStyles||layout?.normal&&decimalFormat(layout.normal)))for(const key of this.inputs[i].keys()){
          const y=Math.floor(key/maxCols),x=key%maxCols;
          const inherited=layout.rowStyles?.[y]||layout.columnStyles?.[x]||layout.normal;
          if(!inherited||this.styles[i][ref(x,y)])continue;
          const pattern=this.precisionAsDisplayed?displayPrecisionFormat(inherited):decimalFormat(inherited);
          if(pattern&&pattern.length<=1024)lines.push('S'+(i*tabStride+key)+'\t'+packField(pattern));
        }
        for(const [addr,style] of Object.entries(this.styles[i])){
          const pattern=this.precisionAsDisplayed?(displayPrecisionFormat(style)||(bands?'General':'')):decimalFormat(style);
          if(!pattern||pattern.length>1024)continue;
          const [x,y]=position(addr);
          lines.push('S'+(i*tabStride+cellKey(y+1,x+1))+'\t'+packField(pattern));
        }
      }
      for(const [addr,key] of Object.entries(this.pictures?.[i]||{})){
        const [x,y]=position(addr);
        lines.push('I'+(i*tabStride+cellKey(y+1,x+1))+'\t'+key);
      }
      for(const view of this.pivots?.[i]||[])pivotRecords(lines,i,view);
      for(const {range:[l,t,r,d]} of this.whatIf[i]){
        const base=i*tabStride;
        lines.push('W'+(base+cellKey(t+2,l+2))+'\t'+(base+cellKey(d+1,r+1)));
      }
      for(const [addr,reading] of Object.entries(this.readings?.[i]||{})){
        const [x,y]=position(addr),id=i*tabStride+cellKey(y+1,x+1);
        const mode=guideTypes.findIndex(([type])=>type===reading.type);
        for(const run of reading.runs)lines.push('K'+id+':'+run.start+':'+run.end+':'+mode+'\t'+packField(run.text));
      }
      for(const table of this.tables[i]){
        const [l,t,r,d]=table.range;
        const origin=i*tabStride;
        const labels=table.columns.map(c=>packField(c.name).replaceAll('\t','\x01t'));
        lines.push(['B'+(origin+cellKey(t+1,l+1)),origin+cellKey(d+1,r+1),
          +(table.header!==false),+!!table.totals,packField(table.name),...labels].join('\t'));
      }
      for(const y of this.hiddenRows[i])lines.push('H\t'+(i*maxRows+y));
      for(const y of this.filteredRows[i])lines.push('F\t'+(i*maxRows+y));
    }
    if(this.dataModel){
      const {table,links,measures}=this.dataModel;
      const field=s=>packField(s).replaceAll('\t','\x01t');
      lines.push('Y\t'+field(table));
      for(const link of links)lines.push(['YD',field(link.field),field(link.table),field(link.key),...(link.from?[field(link.from)]:[])].join('\t'));
      const expressions=measures.some(m=>m.op==='FORMULA')?compileMeasures(this.dataModel,this.tables.flat()):null;
      for(const m of measures)lines.push(['YM',field(m.name),field(expressions?.get(m)?.source??m.column),field(m.op)].join('\t'));
    }
    for(const {scope,name,formula} of this.names)lines.push('N'+(scope??maxSheets)+'\t'+name+'\t'+packField(formula));
    return lines;
  }
  evaluateEdits(index,delta){
    if(this.calculationMode!=='auto')return deferCalculation(this,this,index,delta);
    if(!this.computeFilters&&(this.dependencies||this.numeric)&&delta.every(([, ,before,after])=>before!==''&&after!==''&&!/^[=@+]/.test(before)&&!/^[=@+]/.test(after))){
      const ids=delta.map(([x,y])=>index*tabStride+cellKey(y+1,x+1));
      if(this.numeric?editNumeric(this,ids):applyBloodPatch(this,ids))return;
    }
    this.evaluate();
  }
  evaluate(){
    // Filtering needs the calculated values of the source columns. Compute
    // that mask once, then supply it to Blood for SUBTOTAL and AGGREGATE.
    this.calculate(Date.now()/86400000+25569);
  }
  calculate(now,replay=null){
    const steps=this.calculationSteps(now);
    let step=steps.next();
    while(!step.done){
      const reply=replay?replay(step.value,now):runBloodWorkbook(engine,step.value,now);
      step=steps.next(reply);
    }
  }
  // Each yield is one complete request to Blood. Both the interactive and
  // worker drivers rebuild filters from the first pass before a second pass.
  *calculationSteps(now){
    this.pendingCalculation=null;this.heldGraph=null;
    this.lastCalculation=now;
    if(!this.computeFilters)return yield* this.calculateCells();
    this.filteredRows=this.tabs.map(()=>new Set());
    yield* this.calculateCells();
    this.filteredRows=this.computeFilters(this);
    if(this.filteredRows.some(rows=>rows.size))yield* this.calculateCells();
    this.dependencies=null;
  }
  sourceLines(trace=false){
    const lines=this.header();
    if(trace)lines.push(this.captureReads?'P\tobserve':'P\t1');
    const labels=(this.r1c1||this.formulaLanguage||this.formulaSyntax)&&this.capturesFormats;
    this.inputs.forEach((cells,i)=>{
      for(const [key,v] of cells){
        const id=i*tabStride+key;
        if(labels&&v.startsWith('=')){
          const text=this.r1c1?formulaR1C1(v,key%maxCols,Math.floor(key/maxCols)):v;
          const shown=this.formulaLanguage||this.formulaSyntax?localFormula(text,this,i):text;
          if(shown!==v)lines.push('ZA'+id+'\t'+packField(shown));
        }
        lines.push(id+'\t'+packCellText(v));
      }
    });
    return lines;
  }
  // Keep one plan per calculation. Only a pure data grid can omit inputs
  // safely, since a formula in another column could spill into this one.
  literalColumns(){
    if(this.iteration||this.ruleSnapshot?.length||this.inputs.reduce((n,a)=>n+a.size,0)<8192)return null;
    if(this.results.reduce((n,r)=>n+r.columns.size,0)>maxCols)return null;
    const columns=new Map();
    for(const [i,cells] of this.inputs.entries()){
      if(cells.size!==this.results[i].cells.size)return null;
      for(const text of cells.values())if(/^[=@+]/.test(text))return null;
      for(const [x,rows] of this.results[i].columns){
        const last=i*tabStride+cellKey(rows.at(-1),x);
        columns.set(i*maxCols+x-1,{i,x,rows,source:'ZP'+last+'\t'+rows.length});
      }
    }
    return columns;
  }
  readColumns(requests,now){
    const columns=this.probeColumns;
    // Each failed pass supplies a new set of *actual* reads, including
    // names, sparse ranges and computed addresses. No tentative answer
    // is displayed. Deeply indirect references get a full input pass.
    const header=this.header();
    for(let attempt=0;attempt<3;attempt++){
      const lines=header.slice();
      for(const item of columns.values())lines.push(item.source);
      lines.push(requests);
      const raw=runBloodWorkbook(engine,lines.join('\n'),now);
      if(!raw.startsWith('\x02'))return raw;
      for(const key of raw.slice(1,-1).split('\n')){
        const column=columns.get(+key);
        if(!column||!column.source.startsWith('ZP'))return;
        const {i,x,rows}=column;
        column.source=rows.map(y=>{
          const id=cellKey(y,x);
          return (i*tabStride+id)+'\t'+packCellText(this.inputs[i].get(id));
        }).join('\n');
      }
    }
  }
  probe(expressions,scalar=false){
    if(!expressions.length)return [];
    const output=expressions.map(()=>[]);
    const requests=expressions.map(({i,x,y,formula,advanced})=>
      (advanced?'UA':scalar?'US':'U')+(i*tabStride+cellKey(y+1,x+1))+'\t'+packField(formula)).join('\n');
    const now=this.lastCalculation??Date.now()/86400000+25569;
    let raw;
    if(scalar&&this.probeColumns&&!expressions.some(e=>e.advanced)){
      try{raw=this.readColumns(requests,now)}catch{/* Retry once with every input. */}
      if(raw==null)this.probeColumns=null;
    }
    if(raw==null){
      const lines=this.sourceLines();
      if(scalar)for(const record of this.ruleSnapshot||[])lines.push(record);
      lines.push(requests);
      raw=runBloodWorkbook(engine,lines.join('\n'),now);
    }
    for(const item of bloodResults(raw)){
      const index=item.id-probeBase;
      if(!output[index])throw Error('Unexpected worksheet validation response.');
      output[index].push(item);
    }
    return output;
  }
  seek(output,changing,goal,now){
    const lines=this.sourceLines();
    lines.push('G'+output+'\t'+changing+'\t'+goal);
    const [point,result]=bloodResults(runBloodWorkbook(engine,lines.join('\n'),now));
    if(point?.id!==changing||result?.id!==output||point.type!==1||result.type!==1)
      throw Error('Goal Seek could not calculate these cells.');
    return {point:point.text,result:result.text};
  }
  solverSpills(lines){
    this.results.forEach(({cells},tab)=>{
      for(const [key,cell] of cells){
        const size=cell.array?.DynamicAnchor||cell.array?.ArrayAnchor;
        if(size&&size[0]*size[1]>1)lines.push(['RS',tab*tabStride+key,...size].join('\t'));
      }
    });
  }
  macroSolution(tab,command,now){
    const lines=this.sourceLines();
    lines.push('RX'+tab+'\t'+packField(command));
    this.solverSpills(lines);
    const result=[...bloodResults(runBloodWorkbook(engine,lines.join('\n'),now))];
    if(result.pop()?.type!==24||result.length<2||
        result.some(row=>row.type!==1||!Number.isFinite(+row.text)||Math.floor(row.id/tabStride)!==tab))
      throw Error('Invalid Solver response.');
    return result.map(row=>({key:row.id%tabStride,value:row.text}));
  }
  optimize(task,now){
    return this.solverResult(task,runBloodWorkbook(engine,this.solverSource(task),now));
  }
  solverSource({objective,direction,goal=0,nonnegative=true,cells,domains,rules,method='2',starts=1,iterations=200,forward=false}){
    const lines=this.sourceLines();
    const config=String(method)==='1'?[1,starts,iterations,+forward]:[];
    if(!['1','2'].includes(String(method)))throw Error('Choose a supported solving method.');
    lines.push(['R',objective,direction,goal,+nonnegative,...config].join('\t'));
    this.solverSpills(lines);
    cells.forEach((id,j)=>lines.push(['RA',id,domains[j]].join('\t')));
    for(const r of rules)lines.push(['RC',r.left,r.relation,r.right==null?r.number:'@'+r.right].join('\t'));
    return lines.join('\n');
  }
  solverResult({objective,direction,cells,domains,rules,method='2',starts=1},response){
    const values=[...bloodResults(response)];
    const info=values.pop(),ids=[objective,...cells];
    if(info?.type!==24||ids.length!==values.length||values.some((v,j)=>v.id!==ids[j]||v.type!==1||!Number.isFinite(+v.text)))
      throw Error('Invalid Solver result.');
    const [tag,...stats]=info.text.split('\t'),rates=stats.map(Number);
    const mixed=domains.some(d=>d>0);
    const [score,...inputs]=values.map(v=>+v.text);
    if(String(method)==='1'){
      if(tag!=='NLP'||mixed||rates.length!==1||rates[0]!==starts)throw Error('Invalid nonlinear Solver diagnostics.');
      return {value:score,x:inputs,dual:null,nonlinear:true,iterations:info.width,evaluations:info.height};
    }
    if(tag!=='LP'||(mixed?stats[0]!=='MIP':direction!==3&&
      (rates.length!==cells.length+rules.length||!rates.every(Number.isFinite))))throw Error('Invalid Solver diagnostics.');
    const dual=mixed||direction===3?null:{reduced:rates.slice(0,cells.length),prices:rates.slice(cells.length)};
    return {value:score,x:inputs,dual,nodes:info.width,pivots:info.height};
  }
  *calculateCells(){
    this.imageRequests=[];
    this.requests=[];
    this.numeric=null;
    this.iterationReport=null;
    if(!this.precisionAsDisplayed&&!this.captureReads&&!this.iteration&&!this.heldValues?.length&&prepareNumeric(this))return;
    const lines=this.sourceLines(true);
    for(const record of this.heldValues||[])lines.push(record);
    let dependencies=new DependencyIndex();
    const {checks,states,pending}=conditionQueries(book.sheets,lines);
    const output=yield lines.join('\n');
    const results=this.tabs.map(()=>({cells:new Map(),rows:new Map(),columns:new Map()}));
    const cards=new Map();
    let anchor,fixed;
    for(const {id,type,width,height,text} of bloodResults(output)){
      if(type===25){this.iterationReport={passes:id,delta:+text,status:height,members:[]};continue}
      if(type===26){this.iterationReport.members.push(id);continue}
      if(type===27){
        results[Math.floor(id/tabStride)].cells.get(id%tabStride).blocked=[width,height];
        continue;
      }
      if(type===21){dependencies=null;continue}
      if(type===30){this.requests.push(JSON.parse(text));continue}
      if(type===23){this.imageRequests.push(text);continue}
      if(type===22){
        const cell=results[Math.floor(id/tabStride)].cells.get(id%tabStride);
        if(text)cards.set(width,JSON.parse(text));
        cell.rich=cards.get(width);
        if(cell.type===1)cell.formatted=preferredNumber(cell.text,cell.rich,cell.formatted,this.date1904);
        continue;
      }
      if(type===20){dependencies?.add(id,width,height);continue}
      if(id>=probeBase){
        const {enabled,key,threshold}=checks[id-probeBase];
        if(threshold){if(type===1)states.set(threshold,+text);continue}
        if((type===4&&text==='TRUE')||(type===1&&+text!==0))enabled.add(key);
        continue;
      }
      if(id>=linkBase){
        const cell=results[Math.floor((id-linkBase)/tabStride)].cells.get(id%tabStride);
        if(cell)cell.link=text.startsWith('#')?{type:'Internal',location:text.slice(1)}:{type:'External',target:text};
        continue;
      }
      const tab=Math.floor(id/tabStride),key=id%tabStride,y=Math.floor(key/16384)+1,x=key%16384+1;
      const {cells,rows,columns}=results[tab];
      const raw=this.inputs[tab].get(key);
      let array;
      if(width>1||height>1||width===1&&height===0){
        anchor=[y,x];
        fixed=!!this.arrayTargets[tab]?.get(key)?.[0];
        array=fixed?{ArrayAnchor:[width,height||1]}:{DynamicAnchor:[width,height||1]};
      }else if(width===0)array=fixed?{ArrayChild:anchor}:{DynamicChild:anchor};
      cells.set(key,{type,text,array,formatted:type===1?defaultDisplay(raw,text,this.date1904):text});
      if(!rows.has(y))rows.set(y,[]);
      if(!columns.has(x))columns.set(x,[]);
      rows.get(y).push(x);
      columns.get(x).push(y);
    }
    for(const {rows,columns} of results){
      for(const group of [rows,columns])for(const values of group.values())values.sort((a,b)=>a-b);
    }
    // Private comparison trials need this pass's reads even if a filter or
    // conditional format rules out using them for incremental edits.
    if(this.captureReads)this.observedReads=dependencies?.reads;
    this.dependencies=this.captureReads||checks.length||pending.length?null:dependencies;
    this.pendingRules=pending;
    this.ruleSnapshot=pending.length?this.heldValues:null;
    this.conditions=states;
    this.ruleStats=new Map();
    this.results=results;
    this.probeColumns=pending.length?this.literalColumns():null;
  }
}
