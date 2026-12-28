"use strict";
// Blood compiles arithmetic and numeric reductions to a reusable stack
// program. Keep a private snapshot per workbook and stage writes in Wasm.
// Failed speculation never mutates the displayed result or the retained plan.
function numericCall(source,count,previous){
  const compile=!previous;
  const capacity=compile?Math.min(2000000,count*10+1024):previous.code.length;
  const input=new TextEncoder().encode(source);
  const padded=Math.ceil(input.byteLength/8)*8;
  const size=padded+capacity*8+count*12;
  const start=engine.blood_alloc(size,16)>>>0;
  if(!start)return null;
  try{
    const code=start+padded,values=code+capacity*8,flags=values+count*8;
    const memory=engine.memory.buffer;
    new Uint8Array(memory,start,input.byteLength).set(input);
    if(previous){
      new Float64Array(memory,code,capacity).set(previous.code);
      new Float64Array(memory,values,count).set(previous.values);
    }
    const run=compile?engine.compile_numeric:engine.edit_numeric;
    const length=run(start,input.byteLength,code,capacity,values,count,flags,count);
    if(!length)return null;
    const buffer=engine.memory.buffer; // the call can grow memory
    return {
      code:compile?new Float64Array(buffer,code,length).slice():previous.code,
      values:new Float64Array(buffer,values,count).slice(),
      flags:new Uint32Array(buffer,flags,count).slice()
    };
  }finally{engine.blood_free(start,size)}
}

// An edit can update thousands of values in one call. Format only those the
// viewport, export or API actually reads from the committed numeric buffer.
class NumericCell{
  constructor(state,slot){
    this.state=state;
    this.slot=slot;
    this.type=1;
  }
  get text(){return String(this.state.values[this.slot])}
  get formatted(){
    const {inputs,keys}=this.state;
    return defaultDisplay(inputs.get(keys[this.slot]),this.text);
  }
}

function prepareNumeric(m){
  if(m.inputs.length!==1||m.arrayTargets?.[0]?.size||m.names.length||m.tables[0].length||m.whatIf[0].length||m.pictures?.[0]||m.date1904||m.dateOrder==='DMY'||book.sheets[0]?.rules?.length)return false;
  const inputs=m.inputs[0],n=inputs.size;
  // Skip the speculative compile for tiny sheets and very large sources.
  if(n<128||n>blockLimit)return false;
  const source=[],keys=[];
  let length=0;
  for(const [id,raw] of inputs){
    length+=raw.length+14;
    if(length>16777216||/[\n\x01\0]/.test(raw))return false;
    source.push(id+'\t'+raw);
    keys.push(id);
  }
  const compiled=numericCall(source.join('\n'),n);
  if(!compiled)return false;
  const {code,values,flags}=compiled;
  const cells=new Map(),rows=new Map(),columns=new Map(),slots=new Map();
  const state={code,values,keys,slots,inputs,labels:flags};
  for(let i=0;i<n;i++){
    const key=keys[i],raw=inputs.get(key);
    const y=Math.floor(key/maxCols)+1,x=key%maxCols+1;
    slots.set(key,i);
    cells.set(key,flags[i]?{type:2,text:raw,formatted:raw}:new NumericCell(state,i));
    if(!rows.has(y))rows.set(y,[]);
    if(!columns.has(x))columns.set(x,[]);
    rows.get(y).push(x);
    columns.get(x).push(y);
  }
  for(const group of [rows,columns])for(const list of group.values())list.sort((a,b)=>a-b);
  m.numeric=state;
  m.dependencies=null;
  m.conditions=new Map();
  m.pendingRules=m.ruleSnapshot=null;
  m.ruleStats=new Map();
  m.results=[{cells,rows,columns}];
  return true;
}

function editNumeric(m,ids){
  const state=m.numeric,source=[];
  for(const key of ids){
    const slot=state.slots.get(key),raw=m.inputs[0].get(key);
    if(slot==null||state.labels[slot]||!raw||/[\n\x01\0]/.test(raw))return false;
    source.push(slot+'\t'+raw);
  }
  const result=numericCall(source.join('\n'),state.keys.length,state);
  if(!result)return false;
  state.values=result.values;
  m.ruleStats.clear();
  return true;
}
