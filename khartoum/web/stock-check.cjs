// An independent UTC-calendar oracle with deterministic synthetic prices.
// No quotes, system clocks, data providers or persisted result caches.
'use strict';
const assert=require('node:assert/strict');
const {BloodWorkbook}=require('./model-node.cjs').loadModel();
const serial=ms=>Math.round((ms-Date.UTC(1899,11,30))/86400000);
const day=86400000,start=Date.UTC(2022,11,23),end=Date.UTC(2025,0,10);
let seed=417;
const random=n=>((seed=Math.imul(1664525,seed)+1013904223>>>0)%n);
const tape=[];
for(let ms=start;ms<=end;ms+=day){
  const d=new Date(ms);
  if(!d.getUTCDay()||d.getUTCDay()===6||random(12)===0)continue;
  for(const symbol of ['NORTH','SOUTH']){
    const open=random(5000)+300,close=open+random(60)-30;
    tape.push([symbol,ms,close,open,Math.max(open,close)+random(30),Math.min(open,close)-random(30),random(100000)]);
  }
}
const shuffled=tape.slice();
for(let j=shuffled.length-1;j>0;j--){
  const k=random(j+1);
  [shuffled[j],shuffled[k]]=[shuffled[k],shuffled[j]];
}
function period(ms,interval){
  const d=new Date(ms);
  if(interval===0)return ms;
  if(interval===1)return ms-(d.getUTCDay()+6)%7*day;
  return Date.UTC(d.getUTCFullYear(),d.getUTCMonth(),1);
}
function expected(symbol,first,last,interval,props){
  const groups=new Map();
  for(const row of tape){
    if(row[0]!==symbol)continue;
    const bucket=period(row[1],interval);
    if(bucket<period(first,interval)||bucket>period(last,interval))continue;
    const values=groups.get(bucket)||[];
    values.push(row);groups.set(bucket,values);
  }
  return Array.from(groups,([bucket,values])=>{
    const all=[serial(interval===2?bucket:values[0][1]),values.at(-1)[2],values[0][3],
      Math.max(...values.map(q=>q[4])),Math.min(...values.map(q=>q[5])),values.reduce((sum,q)=>sum+q[6],0)];
    return props.map(k=>all[k]);
  });
}
const model=new BloodWorkbook(['Report','Tape']);
const rows=[['Symbol','Date','Close','Open','High','Low','Volume'],
  ...shuffled.map(q=>[q[0],new Date(q[1]).toISOString().slice(0,10),...q.slice(2)])];
for(const [r,row] of rows.entries())for(const [c,value] of row.entries())model.setUserInput(1,r+1,c+1,String(value));
model.names=[{name:'KH_PriceHistory',scope:null,formula:'Tape!$A$1:$G$'+rows.length}];
const checks=[];
for(let k=0;k<24;k++){
  const interval=k%3,symbol=k%2?'NORTH':'SOUTH',col=k*7+1;
  const first=k<3?start:start+random(500)*day,last=k<3?end:first+(25+random(229))*day;
  const props=k<3?[0,2,3,4,1,5]:Array.from({length:1+random(6)},()=>random(6));
  model.setUserInput(0,1,col,'=STOCKHISTORY("'+symbol+'",'+[serial(first),serial(last),interval,0,...props].join(',')+')');
  checks.push({col,want:expected(symbol,first,last,interval,props)});
}
model.calculate(46000);
let count=0;
for(const {col,want} of checks){
  const first=model.getCell(0,1,col);
  if(want.length*want[0].length>1)assert.deepEqual(first.array.DynamicAnchor,[want[0].length,want.length]);
  for(const [y,row] of want.entries())for(const [x,value] of row.entries()){
    const cell=model.getCell(0,1+y,col+x);
    assert.equal(cell.type,1);
    assert.equal(+cell.text,value);
    count++;
  }
}
console.log(count+' STOCKHISTORY results matched the UTC calendar oracle across '+checks.length+' spills');
