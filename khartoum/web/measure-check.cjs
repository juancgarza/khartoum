'use strict';
// Compare the engine with independent arithmetic over an order ledger.
const assert=require('node:assert/strict');
const {BloodWorkbook,compileMeasures}=require('./model-node.cjs').loadModel();
const m=new BloodWorkbook(['Sales','Rates','Report']);
const table=(i,name,labels,n)=>{
  m.tables[i].push({name,range:[0,0,labels.length-1,n],columns:labels.map(name=>({name}))});
  labels.forEach((label,x)=>m.setUserInput(i,1,x+1,label));
};
const n=12000,groups=137;
table(0,'Sales',['Agent','Price','Units','Cost','Credit]amt'],n);
table(1,'Agents',['Key','Rate'],groups);
const rates=Array.from({length:groups},(_,j)=>j%9/32);
const rows=Array.from({length:n},(_,j)=>[j%groups,(j*17)%100,(j*47)%15,(j*91)%51,j%11]);
const putRow=(j,input)=>input.forEach((v,x)=>m.setUserInput(0,j+2,x+1,String(v)));
rows.forEach((row,j)=>putRow(j,row));
rates.forEach((rate,j)=>[j,rate].forEach((v,x)=>m.setUserInput(1,j+2,x+1,String(v))));
const expr=(name,formula)=>({name,op:'FORMULA',column:'',formula});
const data=m.dataModel={table:'Sales',links:[{table:'Agents',key:'Key',field:'Agent'}],measures:[
  expr('Sales margin','DIVIDE([Gross]-[Expense], [Gross])'),
  expr('Gross',"SUMX('Sales', Sales[Units] * Sales[Price])"),
  expr('Expense',"SUMX(Sales,[Cost]*[Units])"),
  expr('Fee',"SUMX(Sales, Sales[Price]*[Units]*RELATED(Agents[Rate]))"),
  expr('Adjusted','SUMX(Sales,IF([Units]>0,[Credit]]amt],0))'),
  expr('Large orders','COUNTX(Sales,IF(Sales[Units] >= 10, Sales[Price], BLANK()))'),
  expr('Mean','DIVIDE([Gross],COUNTROWS(Sales),0)'),
  expr('Best','MAXX(Sales, [Price]*[Units])'),
  expr('Range','MAX(SUM(Sales[Price]),[Cost total]) - MIN(SUM(Sales[Price]),[Cost total])'),
  expr('Custom','ROUND(ABS(-0.25*([Gross]+[Cost total])),2)'),
  expr('In context','IF(ISFILTERED(Agents[Key]),1,0)'),
  expr('At most one','IF(HASONEVALUE(Sales[Agent]),1,0)'),
  expr('Cross','IF(ISCROSSFILTERED(Sales),1,0)'),
  expr('Price count','COUNTROWS(VALUES(Sales[Price]))'),
  expr('Filtered gross','CALCULATE([Gross], Sales[Units]>=11)'),
  expr('Filtered net','CALCULATE([Gross]-[Expense],FILTER(Sales,Sales[Price]>30),KEEPFILTERS(Sales[Units]>3))'),
  expr('Rate sum','SUM(Agents[Rate])'),
  expr('Active agents','CALCULATE(COUNTROWS(Agents), Sales)'),
  expr('Share','DIVIDE([Gross],SUMX(ALL(Sales),Sales[Price]*Sales[Units]))'),
  expr('All fees','CALCULATE([Fee],REMOVEFILTERS(Agents[Key]))'),
  expr('First agent','CALCULATE([Gross],Agents[Key]=0)'),
  expr('Agent code','SELECTEDVALUE(Agents[Key],-1)'),
  {name:'Cost total',op:'SUM',column:'Cost'}]};
for(const formula of ['=A1+2','SUM(Sales[Missing])','Other[Price]','[Unknown]','SUMX(Agents,[Amount])',
  'SUMX(Sales,RELATED(Sales[Cost]))','SUMX(Sales,SUM(Sales[Cost]))','WEBSERVICE(1)','[Gross]+',
  'CALCULATE(SUM(Sales[Price]),NOW())','CALCULATE([Gross],FILTER(Sales,Agents[Rate]>0.5))',
  'CALCULATE([Gross],Agents[Key]=Sales[Price])','ISFILTERED(Unknown)','HASONEVALUE(Sales)',
  'CALCULATE([Gross],Sales[Price]="abc"&"xyz")','CALCULATE([Gross],OR(Agents[Key]="x",Sales[Price]="y"))',
  '1;2','SUMX(Sales,RELATED(Agents[Missing]))','[Sales margin]','DIVIDE(1,0,[Gross])','(1,0)','IF()','',
  'SUMX(Sales,1)+COUNTROWS(Unknown)','CONCATENATE("a","b")','1.2.3','100&3','('.repeat(70)+'1'+')'.repeat(70)]){
  const bad={...data,measures:[expr('Sales margin',formula),...data.measures.slice(1)]};
  assert.throws(()=>compileMeasures(bad,m.tables.flat()),Error,formula);
}
const conn='"ThisWorkbookDataModel"';
m.setUserInput(2,1,1,'=CUBESET('+conn+'," [Agents].[Key].Members ","Agents",2,"[Measures].[Gross]")');
m.setUserInput(2,2,1,'=CUBERANKEDMEMBER('+conn+',A1,SEQUENCE(CUBESETCOUNT(A1)))');
for(const [j,{name}] of data.measures.entries()){
  const metric='"[Measures].['+name+']"';
  m.setUserInput(2,1,j+2,'=CUBEVALUE('+conn+','+metric+')');
  m.setUserInput(2,2,j+2,'=MAP(A2#,LAMBDA(member,CUBEVALUE('+conn+','+metric+',member)))');
}
let comparisons=0;
function check(){
  m.evaluate();
  const sets=Array.from({length:groups},()=>[]);
  for(const row of rows)sets[row[0]].push(row);
  const total=rows.reduce((acc,r)=>acc+r[1]*r[2],0);
  const fees=rows.reduce((acc,r)=>acc+r[1]*r[2]*rates[r[0]],0);
  const first=sets[0].reduce((acc,r)=>acc+r[1]*r[2],0);
  let prior=Infinity;
  const seen=new Set();
  for(let y=1;y<=groups+1;y++){
    const key=y===1?null:+m.getCell(2,y,1)?.text;
    if(y>1)assert.ok(!seen.has(key)&&sets[key],'Unknown or repeated group '+key);
    seen.add(key);
    const set=y===1?rows:sets[key];
    const sum=f=>set.reduce((v,r)=>v+f(r),0);
    const gross=sum(r=>r[1]*r[2]),costs=sum(r=>r[3]),expense=sum(r=>r[2]*r[3]);
    if(y>1){assert.ok(gross<=prior);prior=gross}
    const expected=[(gross-expense)/gross,gross,expense,sum(r=>r[1]*r[2]*rates[r[0]]),sum(r=>r[2]>0?r[4]:0),
      sum(r=>+(r[2]>=10)),gross/set.length,Math.max(...set.map(r=>r[1]*r[2])),Math.abs(costs-sum(r=>r[1])),
      (gross+costs)/4,...Array(3).fill(+(y!==1)),new Set(set.map(r=>r[1])).size,
      sum(r=>r[2]>=11?r[1]*r[2]:0),sum(r=>r[1]>30&&r[2]>3?(r[1]-r[3])*r[2]:0),
      y===1?rates.reduce((a,b)=>a+b,0):rates[key],y===1?groups:1,gross/total,fees,first,key??-1,costs];
    for(const [j,v] of expected.entries()){
      const text=m.getCell(2,y,j+2)?.text;
      assert.ok(text&&Math.abs(+text-v)<=1e-12*Math.max(1,Math.abs(v)),data.measures[j].name+' row '+y+' expected '+v+' got '+text);
      comparisons++;
    }
  }
}
check();
rows[39]=[6,6001,2,22,20];putRow(39,rows[39]);rates[6]=.75;m.setUserInput(1,8,2,'.75');check();
console.log('Model measures passed · '+n+' transactions, '+groups+' agents, '+comparisons+' amounts including source changes.');
