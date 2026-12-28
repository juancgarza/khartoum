'use strict';
// The reference scan walks pairs of formulas within each physical line.
// The Blood implementation looks outward from each individual cell.
const assert=require('node:assert/strict');
const {engine,runBloodWorkbook}=require('./model-node.cjs').loadModel();
const runtime={...engine,calculate_workbook:engine.formula_patterns};
const scan=request=>JSON.parse(runBloodWorkbook(runtime,JSON.stringify(request),0));
let seed=18648,cases=0,examined=0,findings=0;
function rand(n){seed=(Math.imul(seed,1664525)+1013904223)>>>0;return Math.floor(seed*n/4294967296)}
function compare(width,height,codes,axis='both'){
  const expected=new Map(),read=i=>codes[i];
  function line(slots,first,last){
    for(let l=0;l<slots.length;l++){
      const match=read(slots[l]);
      if(match<3)continue;
      for(let r=l+2;r<=l+9&&r<slots.length;r++){
        if(read(slots[r])!==match)continue;
        const middle=slots.slice(l+1,r);
        if(middle.length===1){
          const v=read(middle[0]);
          if(v===0||v===match||v>=3&&(v===read(slots[l-1])||v===read(slots[r+1])))continue;
        }else if(middle.some(index=>read(index)!==1))continue;
        for(const cell of middle){
          const row=expected.get(cell)||{cell,above:0,below:0,left:0,right:0};
          row[first]=slots[l];row[last]=slots[r];expected.set(cell,row);
        }
      }
    }
  }
  if(axis!=='down')for(let y=0;y<height;y++)line(Array.from({length:width},(_,x)=>x+width*y),'left','right');
  if(axis!=='across')for(let x=0;x<width;x++)line(Array.from({length:height},(_,y)=>x+width*y),'above','below');
  const actual=scan({width,height,codes,axis});
  assert.deepEqual(actual,[...expected.values()].sort((a,b)=>a.cell-b.cell));
  cases++;examined+=codes.length;findings+=actual.length;
}
for(let i=0;i<400;i++){
  const w=1+rand(21),h=1+rand(37);
  compare(w,h,Array.from({length:w*h},()=>[0,1,1,2,3,3,3,4,4,5][rand(10)]),['down','across','both'][i%3]);
}
for(const [w,h] of [[1,50000],[100,500],[10000,5]]){
  compare(w,h,Array.from({length:w*h},(_,i)=>i%5===1?1:i%19===6?0:3));
}
assert.throws(()=>scan({width:2,height:1,codes:[1]}));
assert.throws(()=>scan({width:1,height:50001,codes:Array(50001).fill(1)}));
console.log(cases+' Blood formula scans agree on '+examined+' cells and '+findings+' findings.');
