'use strict';
const assert=require('node:assert/strict');
const {execFileSync}=require('node:child_process');
const path=require('node:path');
const {BloodWorkbook}=require('./model-node.cjs').loadModel();
const now=45690.75,near=(a,b)=>Math.abs(a-b)<=2e-7*Math.max(1,Math.abs(a),Math.abs(b));
const number=(output,id)=>+output.getCell(0,1+Math.floor(id/16384),id%16384+1).text;
const ids=n=>Array.from({length:n},(_,j)=>j);

// Microsoft Support, "Using Solver to schedule your workforce".
// A five-day shift rolls over the weekend. There are multiple optima.
const plan=new BloodWorkbook(['Staff']);
const demand=[17,13,15,17,9,9,12];
plan.setUserInput(0,3,1,'=SUM(A5:A11)');
for(const j of ids(7)){
  const col='CDEFGHI'[j];
  plan.setUserInput(0,j+5,1,'1');
  for(const i of ids(7))plan.setUserInput(0,i+5,j+3,String(+( (j+7-i)%7<5 )));
  plan.setUserInput(0,12,j+3,'=SUMPRODUCT($A$5:$A$11,'+col+'5:'+col+'11)');
  plan.setUserInput(0,14,j+3,String(demand[j]));
}
const task={objective:2*16384,direction:2,domains:Array(7).fill(1),cells:ids(7).map(j=>(4+j)*16384),
  rules:ids(7).map(j=>({left:11*16384+j+2,relation:3,right:13*16384+j+2}))};
const result=plan.optimize(task,now);
assert.equal(result.value,20);
assert.equal(result.dual,null);
assert.equal(result.x.reduce((a,b)=>a+b,0),20);
assert.ok(result.x.every(x=>Number.isInteger(x)&&x>=0));
assert.ok(demand.every((d,i)=>result.x.reduce((s,x,j)=>s+((i+7-j)%7<5?x:0),0)>=d));
plan.calculate(now);
assert.equal(number(plan,task.objective),7);
console.log('Solver matched the minimum staff of 20 with all seven days covered');

function check({a,b,cost,initial,domains,lower,upper,relations,nonnegative,direction,optimum}){
  const m=new BloodWorkbook(['Case']),cells=ids(cost.length);
  const last=String.fromCharCode(64+cells.length),record=16384,ruleId=i=>(2+i)*record+cells.length;
  const put=(r,c,v)=>m.setUserInput(0,r+1,c+1,String(v));
  cells.forEach(j=>put(0,j,initial[j]));
  for(const [i,row] of [cost,...a].entries()){
    row.forEach((v,j)=>put(i+1,j,v));
    put(i+1,cells.length,'=SUMPRODUCT($A$1:$'+last+'$1,A'+(i+2)+':'+last+(i+2)+')');
  }
  const rules=b.map((v,i)=>({left:ruleId(i),relation:relations[i],number:v}));
  for(const j of cells){
    rules.push({left:j,relation:3,number:lower[j]},{left:j,relation:1,number:upper[j]});
  }
  const objective=record+cells.length;
  const {x,value,dual}=m.optimize({objective,direction,cells,nonnegative,domains,rules},now);
  assert.ok(near(value,optimum),'expected objective '+optimum+', got '+value);
  for(const [i,v] of x.entries()){
    if(domains[i])assert.ok(Number.isInteger(v));
    if(domains[i]===2)assert.ok(v===0||v===1);
    put(0,i,v);
  }
  m.calculate(now);
  assert.ok(near(number(m,objective),value));
  for(const {left,relation,number:limit} of rules){
    const v=number(m,left);
    assert.ok(near(v,limit)||(relation===1?v<limit:relation===3&&v>limit));
  }
  if(domains.some(Boolean))assert.equal(dual,null);
  else{
    const sign=direction===1?1:-1;
    const {prices,reduced}=dual;
    assert.ok(near(value,rules.reduce((s,r,i)=>s+prices[i]*r.number,0)));
    for(const j of cells){
      const rate=rules.reduce((s,r,i)=>s+prices[i]*(i<a.length?a[i][j]:+(r.left===j)),0);
      assert.ok(near(cost[j],rate+reduced[j]));
      assert.ok(near(x[j]*reduced[j],0)&&sign*reduced[j]<1e-7);
    }
    for(const [i,r] of rules.entries()){
      if(r.relation!==2)assert.ok(prices[i]*(2-r.relation)*sign>=-1e-7);
      assert.ok(near((number(m,r.left)-r.number)*prices[i],0));
    }
  }
}

const example={a:[[1,1],[1,-1]],b:[7,2],cost:[5,3],initial:[0,1],domains:[0,0],lower:[0,0],upper:[12,12],
  relations:[1,1],nonnegative:true,direction:1,optimum:30};
check(example);
check({...example,domains:[1,1],optimum:29});
if(process.env.SCIPY){
  const cases=JSON.parse(execFileSync(process.env.PYTHON||'python3',[path.join(__dirname,'solver_oracle.py')],{
    env:{...process.env,OMP_NUM_THREADS:'1',OPENBLAS_NUM_THREADS:'1'},maxBuffer:4*1024*1024
  }));
  let failed=0;
  for(const [trial,problem] of cases.entries()){
    try{check(problem)}catch(e){failed++;console.error('Trial '+trial+' failed',e.message)}
  }
  assert.equal(failed,0);
  console.log(cases.length+' linear, integer, binary and mixed models matched SciPy/HiGHS');
}
