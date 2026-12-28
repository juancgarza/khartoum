'use strict';
// Compare the shipped Blood engine against simple independent scans. The
// expected results use the full lists, not the profiler's running estimates.
const assert=require('node:assert/strict');
const {engine,runBloodWorkbook}=require('./model-node.cjs').loadModel();
const runtime={...engine,calculate_workbook:engine.profile_data};
function profile(frame,ignore_case=false){
  return JSON.parse(runBloodWorkbook(runtime,JSON.stringify({frame,ignore_case}),0));
}
const near=(value,expected)=>assert(Math.abs(+value.slice(1)-expected)<=1e-10*Math.max(1,Math.abs(expected)),[value,expected]);
const count=(list,cond)=>list.filter(cond).length;
const first=(list,cond)=>list.findIndex(cond)+1;
let seed=19040229,columns=0,cells=0;
function rand(n){seed=(Math.imul(seed,1664525)+1013904223)>>>0;return Math.floor(n*seed/4294967296)}
function verify(p,list,ignore){
  columns++;cells+=list.length;
  const empty=v=>v===''||v==='s',error=v=>v.startsWith('e'),populated=v=>!error(v)&&!empty(v);
  const key=v=>v[0]==='s'&&ignore?v.normalize('NFC').toUpperCase():/^[ndt]/.test(v)?v[0]+(+v.slice(1)):v;
  const good=list.filter(populated),numbers=good.filter(v=>v[0]==='n').map(v=>+v.slice(1));
  assert.equal(p.valid,good.length);
  assert.equal(p.errors,count(list,error));assert.equal(p.empty,count(list,empty));
  assert.equal(p.empty_text,count(list,v=>v==='s'));
  assert.equal(p.first_error,first(list,error));assert.equal(p.first_empty,first(list,empty));
  for(const [field,tag] of [['numbers','n'],['dates','d'],['times','t'],['texts','s'],['booleans','b']])
    assert.equal(p[field],count(good,v=>v[0]===tag));
  const freq=new Map();let repeated=0;
  for(const [i,v] of list.entries())if(populated(v)){
    const token=key(v);
    if(freq.has(token)){freq.get(token).count++;repeated||=i+1}
    else freq.set(token,{row:i+1,count:1});
  }
  const bins=[...freq.values()].sort((a,b)=>b.count-a.count||a.row-b.row);
  assert.equal(p.first_repeat,repeated);assert.equal(p.distinct,bins.length);
  assert.equal(p.unique,count(bins,b=>b.count===1));assert.deepEqual(p.common,bins.slice(0,8));
  if(numbers.length){
    const total=numbers.reduce((a,b)=>a+b,0),average=total/numbers.length;
    near(p.total,total);near(p.average,average);
    near(p.minimum,Math.min(...numbers));near(p.maximum,Math.max(...numbers));
    if(numbers.length>1)near(p.deviation,Math.sqrt(numbers.reduce((a,b)=>a+(b-average)**2,0)/(numbers.length-1)));
    else assert.equal(p.deviation,'');
  }else assert.equal(p.total,'');
}
const pool=['','s','n0','n-0','n1.000','s1','b0','b1','t0.5','t1','d1','d45551','d45551.0',
  'sNorth','sNORTH','sÉ','se\u0301','s=x','s  ','s#REF!','s🐴','e#REF!','e#DIV/0!'];
for(let pass=0;pass<90;pass++){
  const ignore=pass%2===1,width=1+rand(11),rows=rand(301);
  const frame={columns:Array.from({length:width},(_,j)=>'C'+j),
    cells:Array.from({length:width*rows},()=>rand(3)?pool[rand(pool.length)]:'n'+(rand(2000)-1000)/8)};
  const result=profile(frame,ignore);
  for(const [j,p] of result.entries())verify(p,frame.cells.filter((v,k)=>k%width===j),ignore);
}
const ids=Array.from({length:50000},(_,i)=>'n'+i);
verify(profile({columns:['Key'],cells:ids})[0],ids,false);
assert.throws(()=>profile({columns:['Bad'],cells:['nNaN']}));
assert.throws(()=>profile({columns:['Ragged','Other'],cells:['n3']}));
assert.throws(()=>profile({columns:['Oversize'],cells:[...ids,'n1']}));
console.log('Blood profiles matched independent counts, frequencies and statistics across '+columns+' columns and '+cells+' cells.');
