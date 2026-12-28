'use strict';
// Separate UTC calendar calculation (post-1900), plus sheet TREND/GROWTH.
const assert=require('node:assert/strict');
const {engine,runBloodWorkbook,BloodWorkbook}=require('./model-node.cjs').loadModel();
const payload={...engine,calculate_workbook:engine.fill_series};
const lines=[],truth=[],millis=86400000,offset=25569;
const iso=(y,m,d)=>Date.UTC(y,m,d)/millis+offset;
function expected(seed,n,mode){
  let date=Math.floor(seed),dir=Math.sign(n),fraction=seed-date;
  if(mode==='weekday'){
    let pending=Math.abs(n);
    while(pending){
      date+=dir;
      const day=new Date((date-offset)*millis).getUTCDay();
      if(day!==0&&day!==6)pending--;
    }
    return date+fraction;
  }
  if(mode==='day')return seed+n;
  if(!n)return seed;
  const start=new Date((date-offset)*millis);
  const y=start.getUTCFullYear(),m=start.getUTCMonth()+n*(mode==='year'?12:1);
  const last=new Date(Date.UTC(y,m+1,0)).getUTCDate();
  return iso(y,m,mode==='end'?last:Math.min(last,start.getUTCDate()))+fraction;
}
for(const mode of ['weekday','day','month','year','end'])for(const step of [1,-1,3,-4]){
  for(const [y,m,d] of [[2020,1,29],[2026,11,25],[2014,0,31],[2050,3,30],[2100,1,28],[2026,11,26],[2026,11,27]]){
    const seed=iso(y,m,d)+0.625,from=-7,count=25;
    lines.push({seeds:[seed],mode,step,stop:'',from,count});
    truth.push(Array.from({length:count},(_,i)=>expected(seed,(i+from)*step,mode)));
  }
}
const model=new BloodWorkbook(['Series']);
for(const mode of ['fit','logFit'])for(let k=1;k<=24;k++){
  const seeds=Array.from({length:k+2},(_,j)=>2+((j+k)*(k+2)+1)%31);
  const from=-2,count=k+8,j=lines.length-truth.length;
  lines.push({seeds,mode,step:1,stop:'',from,count});
  const fn=mode==='fit'?'TREND':'GROWTH';
  model.setUserInput(0,j+1,1,'='+fn+'({'+seeds.join(',')+'},,SEQUENCE(1,'+count+','+(from+1)+'))');
}
model.evaluate();
const results=JSON.parse(runBloodWorkbook(payload,JSON.stringify(lines),0));
assert.equal(results.length,lines.length);
let dates=0,trends=0;
for(const [i,{values}] of results.entries()){
  assert.equal(values.length,lines[i].count);
  if(i<truth.length){assert.deepEqual(values,truth[i]);dates+=values.length;continue}
  for(const [j,v] of values.entries()){
    const x=Number(model.getCell(0,i-truth.length+1,j+1)?.text);
    assert.ok(Math.abs(v-x)<=1e-10*Math.max(1,Math.abs(x)),'trend '+i+','+j+' '+v+' versus '+x);
    trends++;
  }
}
console.log('Fill series matched '+dates+' calendar results and '+trends+' worksheet trend results.');
