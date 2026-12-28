'use strict';
const assert=require('node:assert/strict');
const {execFileSync}=require('node:child_process');
const path=require('node:path');
const {BloodWorkbook}=require('./model-node.cjs').loadModel();
const ids=n=>Array.from({length:n},(_,i)=>i);
const close=(a,b,eps=2e-6)=>Math.abs(a-b)<=eps*Math.max(1,Math.abs(a),Math.abs(b));
const now=45690.75;
// Hock & Schittkowski problem 71, also used in the Ipopt tutorial.
// Four direct bounds, a product inequality and a spherical equality.
const hs=new BloodWorkbook(['HS71']);
['1','5','5','1','=A1*D1*(A1+B1+C1)+C1','=PRODUCT(A1:D1)','=SUMSQ(A1:D1)']
  .forEach((v,j)=>hs.setUserInput(0,1,j+1,v));
function bounds(left,lower,upper){
  return [{left,relation:3,number:lower},{left,relation:1,number:upper}];
}
const hsTask={method:'1',objective:4,cells:ids(4),domains:[0,0,0,0],direction:2,
  rules:[...ids(4).flatMap(j=>bounds(j,1,5)),{left:5,relation:3,number:25},{left:6,relation:2,number:40}]};
for(const forward of [false,true]){
  const solution=hs.optimize({...hsTask,forward},now);
  assert.ok(close(solution.value,17.014017289156,1e-7),JSON.stringify(solution));
  [1,4.74299964,3.82114998,1.37940829].forEach((x,j)=>assert.ok(close(solution.x[j],x,1e-5)));
}
console.log('HS71 matched the reference point with central and forward derivatives');

// Manufacture strictly convex cases with a known unique minimizer by
// choosing the active constraints and their nonnegative multipliers first.
// The target is used in constants, never supplied as an initial solution.
let seed=2903;
function random(n){seed=(Math.imul(seed,1664525)+1013904223)>>>0;return Math.floor(n*seed/4294967296)}
function generate(i){
  const n=2+i%6,cols=ids(n),positive=i%3>0;
  const target=cols.map(()=>random(8)*0.25+(positive?0.5:-1.25));
  const start=cols.map(()=>random(12)*0.5-(positive?0:3));
  const lower=cols.map(()=>positive?0:-3),upper=cols.map(()=>4);
  const squared=cols.map(()=>0.5+random(9)/4),linear=cols.map(()=>0),coupled=(i%4)/5;
  const constraints=[];
  if(i%11===0)lower[0]=upper[0]=target[0];
  if(i%7===0){upper[1]=target[1];linear[1]=-0.5}
  for(const j of ids(1+random(n+1))){
    const a=cols.map(()=>random(9)-4);
    a[j%n]=1;
    const equality=j===0&&i%2===0;
    const curvature=equality||i%5===1?0:random(4)/8;
    const bound=j>=n-1&&!equality?1+random(4):0;
    const multiplier=bound?0:(1+random(10))/4*(equality&&i%4===0?-1:1);
    constraints.push({a,bound,curvature,equality});
    cols.forEach(k=>{linear[k]-=multiplier*a[k]});
  }
  return {start,lower,upper,target,squared,linear,coupled,positive,constraints,sign:i%3===1?-1:1};
}

function check(test,i){
  const {start,lower,upper,target,squared,linear,coupled,positive,constraints,sign}=test;
  const m=new BloodWorkbook(['Quadratic']),put=(r,c,v)=>m.setUserInput(0,r,c+1,String(v));
  const cols=ids(start.length),range='A2:'+String.fromCharCode(64+cols.length)+'2';
  const refs=cols.map(k=>String.fromCharCode(65+k)+'2');
  const sum=parts=>parts.join('+'),dot=a=>sum(cols.map(k=>'('+a[k]+')*'+refs[k]));
  const rules=cols.flatMap(k=>bounds(k,lower[k],upper[k]));
  for(const k of cols){
    put(1,k,start[k]);
    put(2,k,'='+refs[k][0]+'1-('+target[k]+')');
  }
  const q=sum(cols.map(k=>squared[k]+'*'+refs[k]+'^2'));
  put(3,0,'=('+sign+')*(7+'+q+'+'+coupled+'*SUM('+range+')^2+'+dot(linear)+')');
  for(const [j,{a,bound,curvature,equality}] of constraints.entries()){
    put(4+j,0,'='+dot(a)+'+'+curvature+'*SUMSQ('+range+')');
    rules.push({left:(3+j)*16384,relation:equality?2:1,number:bound});
  }
  // Retain a redundant equality on some worksheets to exercise rank loss.
  if(i%10===0)rules.push({...rules[cols.length*2]});
  const task={method:'1',objective:2*16384,cells:cols,domains:cols.map(()=>0),direction:sign===1?2:1,
    forward:i%4>=2,rules,nonnegative:positive};
  const result=m.optimize(task,now);
  const distance=Math.max(...target.map((t,k)=>Math.abs(result.x[k]-t)));
  assert.ok(result.nonlinear&&result.dual===null&&distance<=5e-5&&close(result.value*sign,7,1e-7),
    'Expected 7 and exact point, received '+result.value*sign+' at max distance '+distance);
  return result;
}
const observations=[],failures=[];
for(const i of ids(96)){
  const test=generate(i);
  try{observations.push({...test,result:check(test,i)})}
  catch(e){failures.push([i,e.message])}
}
if(failures.length)console.error(failures);
assert.equal(failures.length,0);
console.log(observations.length+' convex problems matched their constructed minima with active bounds and curved constraints');
if(process.env.SCIPY){
  const report=execFileSync(process.env.PYTHON||'python3',[path.join(__dirname,'solver_smooth_oracle.py')],{
    input:JSON.stringify(observations),encoding:'utf8',env:{...process.env,OMP_NUM_THREADS:'1',OPENBLAS_NUM_THREADS:'1'}
  });
  console.log(report.trim());
}
