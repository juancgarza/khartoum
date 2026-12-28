// Per-engine adapters for the same public workbook cells. The formats differ
// at each API boundary. No formulas are evaluated or optimized by this harness.
'use strict';
const {HyperFormula}=require('hyperformula');
const {runtime,pool,data,read,write,assert,same,checkAll,manifest}=require('./common.cjs');
const now=()=>process.hrtime.bigint();
const ms=t=>Number(now()-t)/1e6;
const formula=f=>f.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'|(?:_xlfn\.|_xlws\.|_xlpm\.)+/gi,p=>p.startsWith('_')?'':p);

function bloodValue(v){
  if(!v)return null;
  switch(v.type){
    case 1:return Number(v.text);
    case 2:return v.text;
    case 4:return v.text==='TRUE';
    case 16:return {error:v.text};
    default:return null;
  }
}
function makeKhartoum(spec,dateOrder='MDY'){
  const tabs=spec.tabs.map(s=>s.name);
  const input=spec.tabs.map(s=>s.cells.map(([r,c,k,v])=>
    [r,c,k==='s'?"'"+v:k==='f'?formula(v):k==='b'?(v?'TRUE':'FALSE'):String(v)]));
  return ()=>{
    const book=new runtime.BloodWorkbook(tabs);
    book.dateOrder=dateOrder;
    const get=(t,r,c)=>bloodValue(book.getCell(t,r,c));
    return {
      get,
      load(){
        for(let t=0;t<input.length;t++)for(const [r,c,v] of input[t])book.setUserInput(t,r,c,v);
        book.evaluate();
      },
      edit(v){
        const [s,r,c]=spec.edit;
        const old=book.getCellContent(s,r,c),text=String(v);
        book.setUserInput(s,r,c,text);
        book.evaluateEdits(s,[[c-1,r-1,old,text]]);
      },
      isFormula:(t,r,c)=>book.getCellContent(t,r,c).startsWith('='),
      close(){book.dispose?.()}
    };
  };
}
function makeHyperFormula(spec){
  const matrices=spec.tabs.map(s=>{
    const a=Array.from({length:s.height},()=>Array(s.width).fill(null));
    for(const [r,c,k,v] of s.cells)a[r-1][c-1]=k==='s'?"'"+v:k==='f'?formula(v):v;
    return a;
  });
  return ()=>{
    const book=HyperFormula.buildEmpty({licenseKey:'gpl-v3'});
    const ids=spec.tabs.map(tab=>book.getSheetId(book.addSheet(tab.name)));
    const at=(t,r,c)=>({sheet:ids[t],row:r-1,col:c-1});
    return {
      get(t,r,c){
        const v=book.getCellValue(at(t,r,c));
        return v&&typeof v==='object'?{error:v.value}:v;
      },
      load(){
        book.suspendEvaluation();
        for(let t=0;t<ids.length;t++)book.setSheetContent(ids[t],matrices[t]);
        book.resumeEvaluation();
      },
      edit(v){
        const [s,r,c]=spec.edit;
        book.setCellContents(at(s,r,c),[[v]]);
      },
      isFormula:(t,r,c)=>book.doesCellHaveFormula(at(t,r,c)),
      close(){book.destroy()}
    };
  };
}
function checkInputs(api,spec){
  for(let t=0;t<spec.tabs.length;t++)for(const [r,c,k,v] of spec.tabs[t].cells){
    if(k==='f'){
      if(!api.isFormula(t,r,c))return false;
    }else if(!same(api.get(t,r,c),v))return false;
  }
  return true;
}
function trial(factory,spec,plan){
  const api=factory();
  const goals=spec.expected.map(row=>row[3]);
  const read=()=>spec.expected.map(([t,r,c])=>api.get(t,r,c));
  const witness=spec.expected[plan?.witness??spec.expected.length-1];
  try{
    let start=now();
    api.load();
    const initial=api.get(witness[0],witness[1],witness[2]);
    const load=ms(start);
    const live=checkInputs(api,spec);
    const before=read();
    if(plan){
      assert(live,'Input fidelity '+spec.id);
      assert(same(initial,witness[3]));
      checkAll(before,goals,spec.id);
    }
    if(!spec.edit||(plan&&!plan.after))return plan?{load}:{before,live};
    start=now();
    api.edit(spec.edit[4]);
    const updated=api.get(witness[0],witness[1],witness[2]);
    const edit=ms(start);
    const after=read();
    api.edit(spec.edit[3]);
    const reset=read();
    if(!plan)return {before,after,reset,live};
    checkAll(after,plan.after,spec.id+' edit');
    assert(same(updated,plan.after[plan.witness]));
    checkAll(reset,goals,spec.id+' reset');
    return {load,edit};
  }finally{api.close()}
}
function execute(name,timed){
  const make={khartoum:makeKhartoum,hyperformula:makeHyperFormula}[name];
  assert(make);
  const plan=timed?read('plan'):null;
  const out={version:name==='khartoum'?runtime.sha256:HyperFormula.version,
    timestamp:new Date().toISOString(),sha256:manifest.sha256,cases:{}};
  if(timed){
    assert.equal(out.version,plan.versions[name]);
    assert.equal(out.sha256,plan.sha256);
  }
  const destination=timed?'timed-'+name:'validation/'+name;
  for(const [idx,item] of pool.entries()){
    const id=item.id;
    if(timed&&!plan.cases[id])continue;
    try{
      const spec=data(id);
      const factory=make(spec);
      if(!timed){
        out.cases[id]=trial(factory,spec,null);
      }else{
        const decision=plan.cases[id];
        trial(factory,spec,decision);
        const results=[];
        for(let j=0;j<plan.repeats;j++)results.push(trial(factory,spec,decision));
        out.cases[id]={load:results.map(r=>r.load)};
        if(decision.after)out.cases[id].edit=results.map(r=>r.edit);
      }
    }catch(e){
      if(timed)throw e;
      console.error('Failed to evaluate',id,e.name);
      out.cases[id]={failed:e.name};
    }
    if(idx%20===0)console.log(name,idx+1,'/',pool.length);
  }
  write(destination,out);
  console.log(name,Object.keys(out.cases).length,timed?'measured':'screened');
}
module.exports={makeKhartoum,trial};
if(require.main===module)execute(process.argv[2],process.argv.includes('--time'));
