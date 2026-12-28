'use strict';
// An independent pass over typed rows. Verify all counts even on pages
// beyond the end, including duplicate IDs and intersecting rule failures.
const assert=require('node:assert/strict');
const {engine,runBloodWorkbook}=require('./model-node.cjs').loadModel();
const runtime={...engine,calculate_workbook:engine.check_table};
const scan=plan=>JSON.parse(runBloodWorkbook(runtime,JSON.stringify(plan),0));
let seed=9707,tables=0,evaluations=0,issues=0;
function random(n){seed=(Math.imul(seed,1664525)+1013904223)>>>0;return Math.floor(n*seed/4294967296)}
const columns=['Order','Units','Price','Total'];
const numeric=n=>'n'+n;
function sale(i){
  const units=random(13)-2,price=(random(30)-2)/4;
  const r=['sP'+i,numeric(units),numeric(price),numeric(units*price)];
  const values=['','s','s  ','sx','sX','s1','n1','n1.0','sStraße','sSTRASSE','e#VALUE!','d1','t1','b1','b0','n0.25','n-7','s=SUM(A1)'];
  for(let j=0;j<random(6);j++)r[random(4)]=values[random(values.length)];
  return r;
}
function check(rows,formulas,offset,limit){
  const present=v=>v&&v[0]!=='e'&&(v[0]!=='s'||v.slice(1).trim());
  const key=v=>v[0]==='n'?numeric(+v.slice(1)):v.toUpperCase();
  const n=v=>v[0]==='n'?+v.slice(1):NaN;
  const freq=new Map();
  for(const [v] of rows)freq.set(key(v),(freq.get(key(v))||0)+1);
  const rules=[],items=[],affected=new Set(),count=[];
  function add(field,rule,match,options={}){
    rules.push({field:columns[field],rule,...options});
    const idx=rules.length;
    const start=items.length;
    for(const [i,row] of rows.entries()){
      if(match(row[field],row,i))continue;
      items.push({rule:idx,row:i+1});affected.add(i);
    }
    count.push(items.length-start);
  }
  add(0,'present',present);
  add(0,'unique',v=>present(v)&&freq.get(key(v))===1);
  add(1,'whole',v=>Number.isInteger(n(v)));
  add(1,'minimum',v=>n(v)>=1,{bound:'1'});
  add(1,'maximum',v=>n(v)<=8,{bound:'8'});
  add(2,'number',v=>v[0]==='n');
  add(2,'no_error',v=>v[0]!=='e');
  add(3,'formula',(v,r,i)=>v[0]!=='e'&&formulas[i*4+3]==='1');
  for(const [field,rule,tag] of [[1,'text','s'],[2,'boolean','b'],[3,'date','d'],[3,'time','t']]){
    add(field,rule,v=>present(v)&&v[0]===tag);
  }
  add(2,'equals',(v,r)=>present(v)&&present(r[1])&&key(v)===key(r[1]),{left:'Units'});
  add(3,'product',(v,r)=>n(v)===n(r[1])*n(r[2]),{left:'Units',right:'Price'});
  add(3,'difference',(v,r)=>n(v)===n(r[1])-n(r[2]),{left:'Units',right:'Price'});
  add(3,'sum',(v,r)=>Math.abs(n(v)-(n(r[1])+n(r[2])))<=.5,{left:'Units',right:'Price',tolerance:'0.5'});
  const plan={frame:{columns,cells:rows.flat()},offset,limit,rules,formulas};
  const report=scan(plan);
  assert.deepEqual(report,{rows:rows.length,total:items.length,affected:affected.size,count,items:items.slice(offset,offset+limit)});
  tables++;evaluations+=rows.length*rules.length;issues+=items.length;
}
for(let i=0;i<360;i++){
  const rows=Array.from({length:random(120)+1},(_,j)=>sale(j));
  const flags=rows.map(()=>random(3)?'0001':'0000').join('');
  check(rows,flags,i%4?random(rows.length*16):0,1+random(32));
}
const max=Array.from({length:50000},(_,i)=>['sZ'+i,'n2','n5','n10']);
max.at(-1)[0]=max[0][0];max.at(-1)[3]='n-1';
check(max,'0001'.repeat(max.length-1)+'0000',0,10);
console.log(tables+' tables · '+evaluations+' row checks · '+issues+' failed conditions verified independently.');
