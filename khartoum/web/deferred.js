"use strict";
// Supply both source and result. The evaluator can still resolve names,
// read an unchanged spill, and inspect the formula from a new cell.
function resultSnapshot(prev,i,key){
  const sheet=prev.results[i]?.cells,first=sheet?.get(key);
  if(!first||first.rich||first.link)return null;
  const id=i*tabStride+key,shape=first.array?.DynamicAnchor||first.array?.ArrayAnchor;
  if(!shape)return [id,0,first.type,first.text];
  const [width,height]=shape,parts=[id,width];
  for(let r=0;r<height;r++)for(let c=0;c<width;c++){
    const cell=sheet.get(key+r*maxCols+c);
    if(!cell||cell.rich||cell.link)return null;
    parts.push(cell.type,cell.text);
  }
  return parts;
}
function heldFormula(parts,pending){
  const [id,width]=parts;
  if(!width){
    pending?.add(id);
    return 'M'+id+'\t'+parts[2]+'\t'+packCellText(parts[3]);
  }
  const height=(parts.length-2)/(2*width),fields=['MA'+id,width,height];
  for(let i=2;i<parts.length;i+=2){
    const n=i/2-1;
    pending?.add(id+Math.floor(n/width)*maxCols+n%width);
    fields.push(parts[i],packCellText(parts[i+1]).replaceAll('\t','\x01t'));
  }
  return fields.join('\t');
}
function pendingResults(){
  const items=[];
  for(const id of model.pendingCalculation){
    const i=Math.floor(id/tabStride),key=id%tabStride;
    if(!model.inputs[i].get(key)?.startsWith('='))continue;
    const data=resultSnapshot(model,i,key);
    if(data)items.push(data);
  }
  return items;
}
// Deferred data can come from an untrusted workbook. Validate the complete
// shape and scalar types before encoding anything in the Blood protocol.
function restoreDeferred(m,items){
  const pending=new Set(),records=[];
  const invalid=()=>{throw Error('Invalid saved calculation result.')};
  if(!Array.isArray(items)||m.calculationMode==='auto')invalid();
  for(const item of items){
    if(!Array.isArray(item)||item.length<4||item.length%2)invalid();
    const [id,w]=item,n=item.length/2-1,h=n/(w||1);
    if(!Number.isSafeInteger(id)||id<0||pending.has(id)||!Number.isInteger(w)||w<0||
        w+id%maxCols>maxCols||!w&&n!==1||n>250000||!Number.isInteger(h)||
        Math.floor(id%tabStride/maxCols)+h>maxRows)invalid();
    const formula=m.inputs[Math.floor(id/tabStride)]?.get(id%tabStride);
    if(!formula?.startsWith('=')||m.calculationMode==='autoNoTable'&&!/^=TABLE\s*\(/i.test(formula))invalid();
    for(let j=2;j<item.length;j+=2){
      const type=item[j],v=item[j+1];
      if(typeof v!=='string'||![1,2,4,16].includes(type)||
         type===1&&(!numeric(v)||!/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(v))||
         type===4&&!['TRUE','FALSE'].includes(v))invalid();
    }
    records.push(heldFormula(item,pending));
  }
  try{
    m.heldValues=records;
    m.evaluate();
    m.pendingCalculation=pending;
  }finally{delete m.heldValues}
}
// Active-sheet F9 releases that sheet. In partial mode, hold only TABLE
// results, letting downstream formulas calculate with those saved numbers.
function deferCalculation(m,prev,index,delta,onlyTab=null){
  const edits=new Set(delta.map(([x,y,,,tab=index])=>tab*tabStride+cellKey(y+1,x+1)));
  const graph=prev.heldGraph||prev.dependencies;
  const dirty=graph&&onlyTab===null?graph.affected(edits):null;
  const freeze=[],pending=new Set();
  for(const [i,cells] of m.inputs.entries()){
    if(i===onlyTab)continue;
    for(const [key,source] of cells){
      const id=i*tabStride+key;
      if(edits.has(id)||!source.startsWith('=')||source!==prev.inputs[i]?.get(key))continue;
      if(onlyTab===null&&m.calculationMode==='autoNoTable'&&!/^=TABLE\s*\(/i.test(source))continue;
      const old=resultSnapshot(prev,i,key);
      if(!old)continue;
      const waiting=prev.pendingCalculation?.has(id)||onlyTab===null&&(!dirty||dirty.has(id));
      freeze.push(heldFormula(old,waiting?pending:null));
    }
  }
  const oldReport=prev.iterationReport;
  try{
    m.heldValues=freeze;
    m.evaluate();
    m.pendingCalculation=pending;
    if(!m.iterationReport&&oldReport?.members.every(id=>pending.has(id)))m.iterationReport=oldReport;
    if(freeze.length&&onlyTab===null&&graph&&delta.every(([, ,before,after])=>!/^[@=+]/.test(before)&&!/^[@=+]/.test(after)))
      m.heldGraph=graph;
  }finally{delete m.heldValues}
}
function calculateActiveSheet(){
  deferCalculation(model,model,book.index,[],book.index);
  resetValues();render();save();notice('Recalculated '+current().name);
}
function isStaleResult(x,y){
  return !!model.pendingCalculation?.has(book.index*tabStride+cellKey(y+1,x+1));
}

function savedExcelScalar(c,strings,errors){
  const type=attr(c,'t'),v=child(c,'v'),text=v?.textContent;
  if(c.hasAttribute('vm')){
    // Pictures, linked records and unknown rich values can all have the
    // same #VALUE! fallback. Use only an actual _error metadata record.
    const index=attr(c,'vm');
    const error=type==='e'&&v&&/^[1-9]\d*$/.test(index)&&errors?.get(+index);
    return error?[16,error]:undefined;
  }
  if(type==='inlineStr')return [2,sharedText(child(c,'is'))];
  if(!v)return;
  if(type==='s'){
    const str=strings[+text];
    if(str!=null)return [2,typeof str==='string'?str:str.text];
  }else if(type==='str')return [2,readExcelString(text)];
  else if(type==='e')return [16,text];
  else if(type==='b')return [4,['1','true'].includes(text)?'TRUE':'FALSE'];
  else if((type==='n'||!type)&&numeric(text))return [1,String(+text)];
}
// Excel stores the last result in <v>. Only use it when calculation on
// save was explicitly disabled. Missing values fall through to Blood.
function readDeferred(next,xml,i,strings,errors){
  const options=next.calculation;
  if(!options||options.onSave||options.mode==='auto')return;
  const s=next.sheets[i],values=new Map(),anchors=[];
  let y=-1;
  for(const row of firstTag(xml,'sheetData')?.children||[]){
    y=attr(row,'r')?+attr(row,'r')-1:y+1;
    let x=-1;
    for(const c of row.children){
      if(c.localName!=='c')continue;
      const [col,r]=attr(c,'r')?position(attr(c,'r')):[x+1,y];x=col;
      const f=child(c,'f');
      const key=r*maxCols+col;
      if(f){
        if(f.hasAttribute('ca')&&!flag(f,'ca'))continue;
        if(options.mode==='autoNoTable'&&attr(f,'t')!=='dataTable')continue;
        if(!s.rows[r]?.[col]?.startsWith('='))continue;
        const p=attr(f,'ref')&&['array','dataTable'].includes(attr(f,'t'))?rangeOf(attr(f,'ref')):null;
        if(p&&(p[0]!==col||p[1]!==r))continue;
        anchors.push([key,p?p[2]-col+1:0,p?p[3]-r+1:1]);
      }
      const scalar=savedExcelScalar(c,strings,errors);
      if(scalar)values.set(key,scalar);
    }
  }
  for(const [key,width,height] of anchors){
    const n=(width||1)*height;
    if(n>250000||n>values.size)continue;
    const parts=[i*tabStride+key,n===1&&values.get(key)?.[0]===16&&values.get(key)[1]==='#SPILL!'?0:width];
    for(let j=0;j<n;j++){
      const k=key+Math.floor(j/(width||1))*maxCols+j%(width||1);
      const pair=values.get(k);
      if(!pair)break;
      values.delete(k);
      parts.push(...pair);
    }
    if(parts.length===2+n*2)(next.pendingResults??=[]).push(parts);
  }
}
