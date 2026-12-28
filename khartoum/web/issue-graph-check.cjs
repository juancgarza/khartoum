'use strict';
// Independent reference. Use all-pairs distances on small graphs to check
// the iterative component traversal and the two linear-time path searches.
const assert=require('node:assert/strict');
const {engine,runBloodWorkbook}=require('./model-node.cjs').loadModel();
function trace(query){
  return JSON.parse(runBloodWorkbook({...engine,calculate_workbook:engine.trace_issues},JSON.stringify(query),0));
}
function expected({patterns,links,focus}){
  const n=patterns.length,ids=patterns.map((_,i)=>i);
  const dist=ids.map(i=>ids.map(j=>i===j?0:Infinity)),arcs=new Set(links);
  const edge=(i,j)=>arcs.has(i*n+j);
  for(const i of ids)for(const j of ids)if(i!==j&&edge(i,j))dist[i][j]=1;
  for(const k of ids)for(const i of ids)for(const j of ids)dist[i][j]=Math.min(dist[i][j],dist[i][k]+dist[k][j]);
  const reaches=(i,j)=>isFinite(dist[i][j]);
  const cycle=ids.map(i=>ids.filter(j=>reaches(i,j)&&reaches(j,i)))
    .map((group,i)=>group.length>1||edge(i,i)?group[0]:n);
  const roots=ids.filter(i=>(cycle[i]===n||cycle[i]===i)&&ids.every(j=>!reaches(j,i)||reaches(i,j)));
  const options=ids.map(i=>roots.filter(j=>reaches(j,i)).sort((a,b)=>dist[a][i]-dist[b][i]||a-b));
  const source=options.map(v=>v[0]),multiple=options.map(v=>v.length>1);
  const distance=ids.map(i=>dist[source[i]][i]);
  const group=source.map(i=>cycle[i]!==n?i:roots.find(j=>cycle[j]===n&&patterns[j]===patterns[i]));
  const parent=ids.map(i=>source[i]===i?i:ids.find(j=>edge(j,i)&&dist[source[i]][j]+1===distance[i]));
  const f=focus-1;
  const toward=focus?ids.map(i=>!reaches(i,f)?n:i===f?i:ids.find(j=>edge(i,j)&&dist[j][f]+1===dist[i][f])):[];
  return {parent,source,group,distance,multiple,cycle,toward};
}
let seed=120819;
const random=n=>Math.floor(n*((seed=(Math.imul(1664525,seed)+1013904223)>>>0)/4294967296));
for(let k=0;k<1000;k++){
  const n=random(20),patterns=Array.from({length:n},()=>random(1+Math.floor(n/4)));
  const links=Array.from({length:random(n*4)},()=>random(n*n));
  const query={patterns,links,focus:random(n+1)},answer=expected(query);
  assert.deepEqual(trace(query),answer,JSON.stringify(query));
  assert.deepEqual(trace({...query,links:[...links,...links].reverse()}),answer,JSON.stringify(query));
  if(!n)continue;
  const cells=()=>Array.from({length:1+random(5)},()=>random(n));
  const bands=Array.from({length:1+random(4)},()=>({inputs:cells(),owners:cells()}));
  const expanded=[...links];
  for(const {inputs,owners} of bands)for(const i of inputs)for(const j of owners)expanded.push(i*n+j);
  const compressed=trace({...query,bands});
  assert.deepEqual(compressed,expected({...query,links:expanded}),JSON.stringify({...query,bands}));
}
const n=50000,patterns=Array(n).fill(0),links=[];
for(let i=0;i<n;i++)for(let d=1;d<=5;d++)links.push(i*n+Math.min(n-1,i+d));
const result=trace({patterns,links,focus:n});
assert.equal(result.distance[n-1],Math.ceil((n-1)/5));
assert.equal(result.parent[n-1],n-6);
assert.equal(result.source[n-1],0);
assert.equal(result.toward[0],4);
assert.equal(result.cycle[n-1],n-1);
assert(result.multiple.every(flag=>!flag));
assert.throws(()=>trace({patterns,links:[...links,1]}),/250,000/);
assert.throws(()=>trace({patterns:[1],links:[]}),/pattern/);
assert.throws(()=>trace({patterns:[0],links:[1]}),/link/);
const all=patterns.map((_,i)=>i);
const dense=trace({patterns,links:[],bands:[{inputs:all.slice(0,n/2),owners:all.slice(n/2)}],focus:n});
assert.equal(dense.toward[0],n-1);
assert.equal(dense.source[n-1],0);
assert.equal(dense.parent[n-1],0);
assert.equal(dense.cycle[0],n);
assert(dense.multiple.every((shared,i)=>shared===(i>=n/2)));
assert.throws(()=>trace({patterns:[0],links:[],bands:[{inputs:[0],owners:[1]}]}),/range/);
console.log('Blood issue paths · 1,000 graphs in both orders, including duplicates · 50,000 cells · 250,000 explicit links or 625,000,000 shared links');
