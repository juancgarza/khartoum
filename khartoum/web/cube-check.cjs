'use strict';
// An independent tabulation of a 50,000-line ledger, including ties,
// unassigned sales, an unused lookup member and a source-row correction.
const assert=require('node:assert/strict');
const {BloodWorkbook}=require('./model-node.cjs').loadModel();
const count=50000,members=1000;
const m=new BloodWorkbook(['Sales','List','Report']);
function table(i,name,fields,rows){
  m.tables[i].push({name,range:[0,0,fields.length-1,rows],columns:fields.map(name=>({name}))});
  fields.forEach((v,x)=>m.setUserInput(i,1,x+1,v));
}
table(0,'Orders',['Key','Amount','Product'],count);
table(1,'Members',['Key','Name'],members);
m.dataModel={table:'Orders',links:[{table:'Members',field:'Key',key:'Key'}],measures:[
  {name:'Revenue',column:'Amount',op:'SUM'},{name:'Products',column:'Product',op:'DISTINCTCOUNT'},
  {name:'Lines',column:'',op:'COUNTROWS'}]};
const source=Array.from({length:count},(_,j)=>[(j*311)%members,Math.floor(j*37/19)%141-10,j%43]);
for(let j=0;j<count;j++)source[j].forEach((n,x)=>m.setUserInput(0,j+2,x+1,String(n)));
for(let j=0;j<members;j++){
  m.setUserInput(1,j+2,1,String(j+1));m.setUserInput(1,j+2,2,'Group '+(j+1));
}
const k='"ThisWorkbookDataModel"';
m.setUserInput(2,1,1,'=CUBESET('+k+'," [Members].[Name].Members ","Members",2,"[Measures].[Revenue]")');
m.setUserInput(2,2,1,'=CUBERANKEDMEMBER('+k+',A1,SEQUENCE(CUBESETCOUNT(A1)))');
for(const [j,{name}] of m.dataModel.measures.entries()){
  m.setUserInput(2,1,j+2,'=CUBEMEMBER('+k+',"[Measures].['+name+']")');
  m.setUserInput(2,2,j+2,'=MAP(A2#,LAMBDA(member,CUBEVALUE('+k+','+'BCD'[j]+'1,member)))');
}
function check(){
  const byId=Array.from({length:members+1},(_,i)=>({name:i===members?'(blank)':'Group '+(i+1),sum:0,items:new Set(),n:0}));
  for(const [id,amount,item] of source){
    const group=byId[(id||members+1)-1];
    group.n++;group.sum+=amount;group.items.add(item);
  }
  byId.sort((a,b)=>Number(!!b.n)-Number(!!a.n)||b.sum-a.sum||(a.name==='(blank)'?1:b.name==='(blank)'?-1:a.name<b.name?-1:a.name>b.name?1:0));
  m.evaluate();
  const cells=(j)=>[1,2,3,4].map(x=>m.getCell(2,j+2,x)?.text);
  for(const [i,g] of byId.entries())assert.deepEqual(cells(i),
    [g.name,...(g.n?[g.sum,g.items.size,g.n].map(String):['','',''])],'Member at rank '+(i+1));
  assert.equal(m.getCell(2,members+3,1),undefined);
}
check();
source[11]=[5,98001,0];
source[11].forEach((n,x)=>m.setUserInput(0,13,x+1,String(n)));
check();
console.log('Cube checks passed · '+count+' records, '+(members+1)+' members, '+(8*(members+1))+' checked results across two calculations.');
