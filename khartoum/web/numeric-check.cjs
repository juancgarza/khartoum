// Differential test for the fast numeric graph. Exercise the exact browser
// bridge, its recovery paths and multiple concurrent, independent workbooks.
const assert=require('node:assert/strict');
const {engine,BloodWorkbook,runBloodWorkbook,bloodResults}=require('./model-node.cjs').loadModel();
let checked=0, seed=49831;
const random=n=>(seed=(Math.imul(seed,1664525)+1013904223)>>>0)%n;
function verify(m){
  const records=['T\tData'];
  for(const [id,raw] of m.inputs[0])records.push(id+'\t'+raw);
  const all=Array.from(bloodResults(runBloodWorkbook(engine,records.join('\n'),46000)));
  assert.equal(all.length,m.results[0].cells.size);
  for(const {id,type,text} of all){
    const cell=m.results[0].cells.get(id);
    assert.equal(cell.type,type);
    assert.equal(type===1?Number(cell.text):cell.text,type===1?Number(text):text,'Cell '+id+' differed: '+cell.text+' vs '+text);
    checked++;
  }
}
function sample(){
  const m=new BloodWorkbook(['Data']);
  m.setUserInput(0,1,1,'Revenue');
  for(let r=2;r<=81;r++){
    const a='A'+r,b='$B$'+r;
    [String(random(100)+1),String(random(90)+1),'=-('+a+'*'+b+'+0.05)/3',
      '='+a+'*2^3-1','='+a+'%*'+b,'=+6e-3+'+b+'/('+a+'+2)',
      '=SUM(A'+r+':F'+r+')'].forEach((v,i)=>m.setUserInput(0,r,i+1,v));
  }
  ['SUM','AVERAGE','MIN','MAX','COUNT','PRODUCT','SUMSQ'].forEach((op,i)=>
    m.setUserInput(0,i+1,8,'='+op+'(G2:G'+(op==='PRODUCT'?7:81)+')'));
  m.evaluate();assert(m.numeric);
  return m;
}
const a=sample(),b=sample();
const first=a.numeric;
for(let i=0;i<32;i++){
  const m=i%2?a:b;
  const delta=[];
  for(let j=0;j<=i%4;j++){
    const x=random(2),y=1+random(80),prev=m.getCellContent(0,y+1,x+1),next=String(1+random(1000)/10);
    m.setUserInput(0,y+1,x+1,next);
    delta.push([x,y,prev,next]);
  }
  m.evaluateEdits(0,delta);
  assert(m.numeric);verify(m);
}
assert.equal(a.numeric,first);
a.setUserInput(0,2,1,'-2');
a.evaluateEdits(0,[[0,1,'2','-2']]);
assert(!a.numeric);
assert.equal(a.getFormattedCellValue(0,2,6),'#DIV/0!');
verify(a);verify(b);
// Both the fast graph and the general evaluator must be usable after a
// depth error. A Wasm trap here would also break the next calculation.
for(const head of ['(','ABS(','IF(TRUE,','SUM(','LET(x,1,','MAX(']){
  for(const levels of [64,150]){
    const text='='+head.repeat(levels)+'2'+')'.repeat(levels);
    const result=[...bloodResults(runBloodWorkbook(engine,'T\tData\n0\t'+text+'\n1\t=6*7',46000))];
    const actual=result.find(c=>c.id===0);
    assert.deepEqual([actual.type,actual.text],levels===64?[1,'2']:[16,'#DEPTH!'],head+levels);
    assert.equal(result.find(c=>c.id===1).text,'42');
  }
}
verify(b);
console.log('Nested functions and post-error recalculation passed.');
console.log(checked+' typed outputs matched the general Blood evaluator.');
