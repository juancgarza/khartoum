'use strict';
// Verify the two graph searches and worksheet groups with independent
// all-pairs shortest paths. This also exercises the browser's Wasm ABI.
const assert=require('node:assert/strict');
const {engine,runBloodWorkbook}=require('./model-node.cjs').loadModel();
const runtime={...engine,calculate_workbook:engine.worksheet_links};
const run=(sheets,focus,links)=>JSON.parse(runBloodWorkbook(runtime,JSON.stringify({sheets,focus,links}),0));
let seed=319467,cases=0,count=0;
function rand(n){seed=(Math.imul(1664525,seed)+1013904223)>>>0;return Math.floor(n*seed/4294967296)}
function check(n,focus,links){
  const ids=Array.from({length:n},(_,i)=>i);
  const d=ids.map(i=>ids.map(j=>i===j?0:n));
  for(const k of links)d[Math.floor(k/n)][k%n]=1;
  for(const k of ids)for(const i of ids)for(const j of ids)d[i][j]=Math.min(d[i][j],d[i][k]+d[k][j]);
  const group=ids.map(i=>ids.find(j=>d[i][j]<n&&d[j][i]<n));
  // Longest chain of strictly preceding groups, counted by repeatedly
  // removing the groups with no other remaining predecessors.
  const rank=ids.map(()=>0),open=new Set(ids);
  for(let level=0;open.size;level++){
    const first=[...open].filter(i=>![...open].some(j=>group[j]!==group[i]&&d[j][i]<n));
    assert(first.length);
    for(const i of first){rank[i]=level;open.delete(i)}
  }
  assert.deepEqual(run(n,focus,links),{group,rank,upstream:d.map(line=>line[focus]),downstream:d[focus]});
  cases++;count+=links.length;
}
for(let t=0;t<320;t++){
  const n=1+rand(32),density=[0,1,3,5,9,15,21,50][t%8],links=[];
  for(let i=0;i<n;i++)for(let j=0;j<n;j++){
    if(i!==j&&(t%3||i<j)&&rand(100)<density)links.push(i*n+j);
  }
  check(n,rand(n),links.reverse());
}
const n=1024,line=Array.from({length:n-1},(_,i)=>i*n+i+1);
assert.deepEqual(run(n,0,line).rank,Array.from({length:n},(_,i)=>i));
assert(run(n,0,[...line,(n-1)*n]).group.every(i=>i===0));
const dense=[];
for(let j=1;j<n&&dense.length<500000;j++)for(let i=0;i<n&&dense.length<500000;i++){
  dense.push(i*n+(i+j)%n);
}
const graph=run(n,0,dense);
assert(graph.group.every(i=>i===0));assert(graph.rank.every(i=>i===0));
assert.equal(graph.downstream[1023],3);assert.equal(graph.upstream[1],3);
for(const args of [[0,0,[]],[1025,0,[]],[2,0,[0]],[3,3,[]],[2,0,[4]]])assert.throws(()=>run(...args));
console.log(cases+' worksheet graphs agree on '+count+' links. A chain, a loop and 500,000 links passed at 1,024 sheets.');
