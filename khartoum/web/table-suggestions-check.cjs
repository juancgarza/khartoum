'use strict';
// Independent exhaustive search over the permitted arithmetic relations.
// Every returned candidate must also be executable as an ordinary check.
const assert=require('node:assert/strict');
const {engine,runBloodWorkbook}=require('./model-node.cjs').loadModel();
const call=(fn,req)=>JSON.parse(runBloodWorkbook({...engine,calculate_workbook:fn},JSON.stringify(req),0));
let seed=9819,tables=0,hints=0,records=0;
function random(n){seed=(Math.imul(seed,1664525)+1013904223)>>>0;return Math.floor(n*seed/4294967296)}
function pairs(out,indexes){
  const choices=[];
  for(const a of indexes)for(const b of indexes)if(a!==b){
    const add=(rule,apply)=>choices.push({rule,left:a+1,right:b+1,field:out+1,tolerance:'1e-9',apply});
    if(a<b){add('product',(x,y)=>x*y);add('sum',(x,y)=>x+y)}
    add('difference',(x,y)=>x-y);
  }
  return choices;
}
function expected(rows,columns,formulas){
  if(rows.length<4)return [];
  const needed=Math.ceil(0.8*rows.length);
  const answers=[],numeric=[];
  const number=v=>v[0]==='n'?+v.slice(1):NaN;
  for(let j=0;j<columns.length;j++){
    const eligible=rows.map((r,i)=>formulas[i*columns.length+j]==='1'&&!r[j].startsWith('e'));
    const matched=eligible.filter(Boolean).length;
    if(matched>=needed)answers.push({field:j+1,rule:'formula',left:0,right:0,tolerance:'',matched,first:eligible.indexOf(false)+1});
    if(rows.filter(r=>Number.isFinite(number(r[j]))).length<needed)continue;
    const results=[];
    for(const {apply,...meta} of pairs(j,numeric.slice(-6))){
      let first=0;
      const actual=[],left=[],right=[];
      for(let i=0;i<rows.length;i++){
        const r=rows[i],a=number(r[meta.left-1]),b=number(r[meta.right-1]),y=number(r[j]);
        if(Math.abs(apply(a,b)-y)<=1e-9){actual.push(y);left.push(a);right.push(b)}
        else if(!first)first=i+1;
      }
      if(actual.length>=needed&&new Set(actual).size>=3&&new Set(left).size>1&&new Set(right).size>1)
        results.push({...meta,matched:actual.length,first});
    }
    results.sort((a,b)=>b.matched-a.matched);
    if(results.length>0&&results[0].matched!==results[1]?.matched)answers.push(results[0]);
    numeric.push(j);
  }
  return answers;
}
function check(rows,formulas,reference){
  const columns=rows[0].map((_,i)=>'F'+(i+1));
  const req={formulas,frame:{columns,cells:rows.flat()}};
  const result=call(engine.suggest_table,req);
  assert.deepEqual(result,reference||expected(rows,columns,formulas));
  for(const {field,rule,left,right,tolerance,matched,first} of result){
    const args={field:columns[field-1],rule,...(left?{left:columns[left-1],right:columns[right-1],tolerance}:{})};
    const checked=call(engine.check_table,{...req,rules:[args]});
    assert.equal(checked.rows-checked.total,matched);
    assert.equal(checked.items[0]?.row||0,first);
  }
  tables++;records+=rows.length;hints+=result.length;
}
const operations=[(a,b)=>a+b,(a,b)=>a*b,(a,b)=>b-a,(a,b)=>a-b];
for(let i=0;i<320;i++){
  const n=random(66)+1,m=random(9)+3,rule=operations[random(4)];
  const rows=[],flags=[];
  for(let y=0;y<n;y++){
    const r=Array.from({length:m},()=>random(25)-6);
    r[m-1]=rule(r[m-3],r[m-2]);
    if(i%4===0)r[m-2]=r[0];
    const record=r.map(n=>'n'+n);
    if(random(6)===0)record[m-1]=['','e#DIV/0!','s12','n101','b0','d5'][random(6)];
    if(i%7===0)record[0]='sZ';
    rows.push(record);
    flags.push(...record.map((_,j)=>j===m-1&&random(9)!==0||j===2&&i%5===0?'1':'0'));
  }
  check(rows,flags.join(''));
}
const long=Array.from({length:50000},(_,i)=>['n'+i,'n'+(1+i%31),'n'+(i*(1+i%31))]);
long.at(-1)[2]='n0';
check(long,'001'.repeat(long.length));
const wide=Array.from({length:3905},()=>Array.from({length:64},()=>String('n'+random(10000))));
check(wide,'0'.repeat(wide.length*64),[]);
console.log(tables+' tables · '+records+' rows · '+hints+' suggestions matched and rechecked individually.');
