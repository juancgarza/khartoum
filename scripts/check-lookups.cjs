#!/usr/bin/env node
'use strict';
// Use a simple linear oracle independent of the worksheet's binary search.
// Each category forms an ordered subsequence, even across holes and errors.
// The expected position is in the original axis, never a compacted list.
const assert=require('node:assert/strict');
const {engine,runBloodWorkbook,bloodResults}=require('../khartoum/web/model-node.cjs').loadModel();
let seed=85321,tested=0;
function pick(n){
  seed=(Math.imul(seed,1664525)+1013904223)>>>0;
  return Math.floor(seed*n/4294967296);
}
function expected(axis,key,direction){
  let result='#N/A';
  for(const [i,value] of axis.entries()){
    if(typeof value!==typeof key||value==='#N/A')continue;
    if(direction>0?value>key:value<key)break;
    result=String(i+1);
    if(value===key&&direction<0)break;
  }
  return result;
}
function tag(n){return 't'+String(n).padStart(4,'0')}
function literal(v){
  return typeof v==='string'?'"'+v+'"':String(v).toUpperCase();
}
function check(axis,keys,direction){
  const lines=['T\tLookup'];
  axis.forEach((v,i)=>{
    if(v!=null)lines.push(i*16384+'\t'+(v==='#N/A'?'=NA()':String(v).toUpperCase()));
  });
  const req=keys.map(literal).join(';'),expr='MATCH({'+req+'},A:A,'+direction+')';
  lines.push('1\t='+expr);
  const results=new Map();
  for(const {id,text} of bloodResults(runBloodWorkbook(engine,lines.join('\n'),46000))){
    if(id%16384===1)results.set((id-1)/16384,text);
  }
  keys.forEach((key,i)=>{
    assert.equal(results.get(i),expected(axis,key,direction),
      'Seed '+seed+', direction '+direction+', key '+literal(key)+', query '+(i+1));
    tested++;
  });
}
for(const size of [1,2,3,7,8,15,16,31,32,63,64,127,189,920,3200]){
  for(const direction of [1,-1]){
    const axis=[],keys=[false,true,tag(0),-1,0,1];
    let n=0,t=0;
    for(let i=0;i<size;i++){
      const choice=pick(10);
      if(choice<2)axis.push(null);
      else if(choice<3)axis.push('#N/A');
      else if(choice<6)axis.push(n+=pick(3));
      else if(choice<9)axis.push(tag(t+=pick(3)));
      else axis.push(i>size/2);
    }
    if(direction<0)axis.reverse();
    for(let i=0;i<96;i++)keys.push(pick(n+3),tag(pick(t+3)));
    check(axis,keys,direction);
  }
}
// A long run without comparable values must not exhaust the budget on
// each search. Change the type at the same midpoint between requests.
const sparse=Array(65536).fill(null);
sparse[0]=1;sparse[5]=tag(1);sparse[65530]=tag(2);sparse[65535]=2;
check(sparse,Array.from({length:96},(_,i)=>i%2?1:tag(2)),1);
console.log('Blood MATCH agreed with the linear scan at '+tested+' positions.');
