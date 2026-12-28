'use strict';
// Independent, generated holdouts. Only example outputs are sent to Blood.
const assert=require('node:assert/strict');
const {engine,runBloodWorkbook}=require('./model-node.cjs').loadModel();
const runtime={...engine,calculate_workbook:engine.flash_fill};
let cases=0,outputs=0;
function predict(rows,format,n=2){
  const expected=rows.map(r=>format(...r));
  const input={width:rows[0].length,cells:rows.flat(),answers:expected.map((v,i)=>i<n?v:'')};
  const result=JSON.parse(runBloodWorkbook(runtime,JSON.stringify(input),0));
  for(const [i,value] of expected.entries())assert.equal(result.values[i],value,
    'Task '+(cases+1)+', '+JSON.stringify(rows[i])+', '+result.values[i]+' / '+value);
  cases++;outputs+=rows.length-n;
}
const first=['Ada','José','Grace','Lucy','Sarah','Joan','Tamar','Ömer','李','René','Tao','Zoë','Tim'];
const last=['Lovelace','García','Hopper','Olsen','Ng','O’Brien','Katzen','Çağrı','星','Berners-Lee','de la Rosa','White','Sun'];
const left=Array.from({length:5000},(_,i)=>[first[i%13],last[(i+Math.floor(i/13))%13]]);
predict(left,(a,b)=>a+' '+b,1);
predict(left,(a,b)=>b+', '+a);
predict(left,(a,b)=>b+', '+a[0]+'.');
predict(left,(a,b)=>(a[0]+'.'+b+'@team.test').toLowerCase(),1);
predict(left,(a,b)=>(a+'.'+b).toLowerCase());
predict(left,(a,b)=>a.toUpperCase()+' '+b.toUpperCase());
const full=left.map(([a,b],i)=>[a+(i%3?' Belle ':' ')+b.split(' ').at(-1)]);
predict(full,name=>name.split(' ').at(-1),3);
predict(full,name=>name.split(' ')[0]);
const emails=left.map(([a,b],i)=>[a+'.'+b+'@'+(i%3?'studio.example':'north.example')]);
predict(emails,addr=>addr.split('@')[1]);
predict(emails,addr=>addr.split('@')[0]);
const ids=left.map((_,i)=>[String(11+i)]);
predict(ids,text=>'S-'+text.padStart(6,'0'),1);
const codes=left.map((_,i)=>['Item #'+(i*13+141)+' / '+i]);
predict(codes,text=>text.match(/\d+/)[0]);
const telephones=left.map((_,i)=>[String(1045551307+i*1721293)]);
predict(telephones,s=>'('+s.slice(0,3)+') '+s.slice(3,6)+'-'+s.slice(6),5);
const plate=left.map(([a,b],i)=>['ID-'+String(i*41+1672).padStart(8,'0')+'-'+a]);
predict(plate,s=>s.split('-')[1],4);
console.log('Flash Fill matched '+outputs+' withheld values across '+cases+' patterns.');
