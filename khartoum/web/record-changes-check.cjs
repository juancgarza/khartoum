'use strict';
// Independent keyed comparison over tagged JS values. Include key collisions,
// shifted data, edited inputs, disabled formula access and formula-only edits.
const assert=require('node:assert/strict');
const {engine,runBloodWorkbook}=require('./model-node.cjs').loadModel();
const runtime={...engine,calculate_workbook:engine.compare_records};
const compare=plan=>JSON.parse(runBloodWorkbook(runtime,JSON.stringify(plan),0));
let seed=82361,scans=0,rows=0,groups=0,values=0,formulas=0;
const random=n=>Math.floor(((seed=(Math.imul(1664525,seed)+1013904223)>>>0)/2**32)*n);
const pick=a=>a[random(a.length)];
function shuffle(list){
  for(let n=list.length;n>1;){const j=random(n--);[list[n],list[j]]=[list[j],list[n]]}
  return list;
}
function typed(raw){
  if(!raw)return null;
  const kind=raw[0],value=raw.slice(1);
  return [kind,'ndt'.includes(kind)?Number(value):value];
}
function oracle(q){
  const statuses=['same','changed','added','removed','duplicate','invalid_key','moved','cells','values','formulas'];
  const summary=Object.fromEntries(statuses.map(name=>[name,0]));
  const index=new Map(),fields={};
  for(const side of ['before','after']){
    const {keys,fields:names,frame:{columns,cells},formulas}=q[side],width=columns.length;
    const keyCols=keys.map(n=>columns.indexOf(n)),compareCols=names.map(n=>columns.indexOf(n));
    for(let base=0;base<cells.length;base+=width){
      const parts=keyCols.map(c=>typed(cells[base+c]));
      const bad=parts.findIndex(p=>p===null||p[0]==='e'||p[0]==='s'&&!p[1].trim())+1;
      const code=bad?Symbol():JSON.stringify(parts);
      if(!index.has(code))index.set(code,{before:[],after:[],bad_key:bad,values:[],formulas:[]});
      index.get(code)[side].push(base/width+1);
    }
    fields[side]=(row,i)=>{
      const j=width*(row-1)+compareCols[i];
      return [typed(cells[j]),formulas?.[j]];
    };
  }
  for(const pair of index.values()){
    const {before:a,after:b}=pair;
    if(pair.bad_key)pair.status='invalid_key';
    else if(a.length>1||b.length>1)pair.status='duplicate';
    else if(!a.length)pair.status='added';
    else if(!b.length)pair.status='removed';
    else{
      if(a[0]!==b[0])summary.moved++;
      pair.status='same';
      q.before.fields.forEach((_,i)=>{
        const [l,lf]=fields.before(a[0],i),[r,rf]=fields.after(b[0],i);
        const changed=l?.[0]==='n'&&r?.[0]==='n'?Math.abs(l[1]-r[1])>Number(q.tolerance||0):
          l?.[0]!==r?.[0]||l?.[1]!==r?.[1];
        if(changed){pair.values.push(i+1);summary.values++}
        if(lf!==rf){pair.formulas.push(i+1);summary.formulas++}
        if(changed||lf!==rf){summary.cells++;pair.status='changed'}
      });
    }
    summary[pair.status]++;
  }
  return {...summary,groups:Array.from(index.values())};
}
function check(q){
  const expected=oracle(q),observed=compare(q);
  assert.deepEqual(observed,expected);
  scans++;groups+=observed.groups.length;values+=observed.values;formulas+=observed.formulas;
  for(const {frame} of [q.before,q.after])rows+=frame.cells.length/frame.columns.length;
}
const special=['','s','s ','e#REF!','e#N/A','s1','s01','sÄ','sÄ','s😀','s奶茶','sσ','s=4+3',
  's"on"','sÀ ','s eF','s.','b0','b1','n0','n-0','n1','n1.0','n1.0000000000000002','d1','t1','t0.5','n1.05','n-1.05'];
for(let i=0;i<180;i++){
  const nk=random(4)+1,nv=random(7)+1,count=5+random(170),mode=random(2),width=nk+nv;
  const text=()=>pick(special);
  const prior=Array.from({length:count},(_,n)=>Array.from({length:width},(_,j)=>({
    raw:j===0&&random(3)?'sID '+n:text(),formula:j>=nk&&random(3)===0?'=RC[-1]*2':''
  })));
  const current=shuffle(structuredClone(prior).filter((_,j)=>j===0||random(9)));
  for(const row of current){
    if(!random(9))row[0].raw='sNew '+random(40);
    for(let j=nk;j<width;j++){
      if(!random(4))row[j].raw=text();
      if(!random(5))row[j].formula=pick(['=RC[-1]*3','','=RC[-1]*2']);
    }
  }
  function frame(src,prefix){
    const headings=Array.from({length:width},(_,n)=>prefix+n);
    const indices=shuffle(headings.map((_,i)=>i));
    const flat=src.flatMap(row=>indices.map(n=>row[n]));
    return {frame:{columns:indices.map(i=>headings[i]),cells:flat.map(c=>c.raw)},keys:headings.slice(0,nk),
      fields:headings.slice(nk),...(mode?{formulas:flat.map(c=>c.formula)}:{})};
  }
  check({before:frame(prior,'f'),after:frame(current,'v'),tolerance:pick(['','0','0.125','1000'])});
}
function big(after){
  const cells=[];
  for(let i=0;i<50000;i++){
    const key=after?49999-i:i;
    cells.push('s'+key,'n'+(key+(after&&key%25===0?1:0)),key%3?'b1':'b0','n1.0');
  }
  return {frame:{columns:['ID','Seats','Sent','Price'],cells},keys:['ID'],fields:['Price','Seats','Sent']};
}
check({before:big(false),after:big(true)});
console.log(scans+' Blood comparisons · '+rows+' records · '+groups+' groups · '+values+' value and '+formulas+' formula changes matched');
