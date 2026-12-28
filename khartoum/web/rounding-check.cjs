'use strict';
// Generate decimal fees as exact integers two places below the unit.
// Both expected totals and the decision about ties come from BigInt.
const assert=require('node:assert/strict');
const {engine,runBloodWorkbook,BloodWorkbook}=require('./model-node.cjs').loadModel();
const runtime={...engine,calculate_workbook:engine.check_rounding};
const report=request=>JSON.parse(runBloodWorkbook(runtime,JSON.stringify(request),0));
let seed=984731,rows=0,cases=0,formulas=0,drifts=0;
const random=n=>Math.floor(((seed=(Math.imul(1664525,seed)+1013904223)>>>0)/2**32)*n);
const sum=a=>a.reduce((a,b)=>a+b,0n);
const round=n=>n<0n?-round(-n):(n+50n)/100n;
for(let places=0;places<=6;places++){
  const units=10**places;
  for(let c=0;c<100;c++){
    const fees=Array.from({length:3+random(240)},()=>BigInt((random(200000)-100000)*100+(random(4)?random(100):50)));
    if(c%10===0)fees.splice(0,fees.length,50n,50n,-50n,50n);
    const lines=sum(fees.map(round)),once=round(sum(fees));
    const expected=[lines,once,once-1n][c%3],basis=['once','both','lines'][Math.floor(c/3)%3];
    const matches=lines===expected?once===expected?'both':'lines':once===expected?'once':'neither';
    const cells=fees.map(n=>'n'+Number(n)/(100*units));
    const target='n'+Number(expected)/units;
    const result=report({cells,target,places,basis});
    const label='places '+places+', case '+c;
    for(const [field,n] of Object.entries({lines,once,delta:lines-once,target:expected})){
      assert.equal(+result[field].slice(1),Number(n)/units,field+', '+label);
    }
    assert.equal(result.matches,matches,label);
    assert.equal(result.passed,!result.drift&&(matches==='both'||matches===basis),label);
    if(result.drift)drifts++;
    assert.equal(result.target_changed,false);
    assert.deepEqual(result.changed,fees.flatMap((n,i)=>n%100n?[i+1]:[]));
    assert.equal(result.numbers,cells.length);
    if(c<10){
      const m=new BloodWorkbook(['Data']);
      cells.forEach((v,i)=>m.setUserInput(0,i+1,1,v.slice(1)));
      const range='A1:A'+cells.length;
      m.setUserInput(0,1,2,'=ROUND(SUM('+range+'),'+places+')');
      m.setUserInput(0,2,2,'=ROUND(SUM(ROUND('+range+','+places+')),'+places+')');
      m.evaluate();
      const actual=result.drift?[result.sheet_once,result.sheet_lines]:[result.once,result.lines];
      for(const [index,value] of actual.entries()){
        assert.equal(+m.getCell(0,index+1,2).text,+value.slice(1),'formula '+index+', '+label);
        formulas++;
      }
    }
    rows+=cells.length;cases++;
  }
}
const limited=report({cells:Array(100000).fill('n.005'),hidden:'1'.repeat(100000)});
assert.equal(limited.changed[99999],100000);assert.equal(limited.hidden.length,100000);
assert.equal(limited.once,'n500');assert.equal(limited.lines,'n1000');
for(const cells of [[],Array(100001).fill('n0'),['nNaN'],['n1e400'],['n-10000000000000'],['n8000000000000','n8000000000000']])
  assert.throws(()=>report({cells}));
console.log({cases,rows,formulas,drifts,maximum:limited.numbers});
