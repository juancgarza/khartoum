'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict'),create=require('../dist/workbook.cjs');
const kind='khartoum',address='Plan!C1',tool='preview_restore',explain='explain_change';
const grant={formulas:true,tools:[tool,explain,'check_cells','preview_inputs']},now=46383.25;
const args={address,relation:'at_most',goalCell:'Plan!D1'};
function open(goal,extra={},scope=grant,limit='8',fmt={}){
  const src=(a,b)=>Buffer.from(JSON.stringify({name:'Plan',index:0,sheets:[
    {name:'Plan',rows:[[a,b,'=A1+B1',goal]],styles:{},...extra},
    {name:'Other',rows:[[limit]],styles:fmt}
  ]}));
  return create().openWorkbook(src('5','5'),kind,'Current',scope,now,{kind,source:src('1','2'),name:'Prior'});
}
test('The nearest candidate would move a calculated goal. Skip it and verify the input and original criterion on the next candidate',()=>{
  const r=open('=B1+3'),p=r.call(tool,args);
  assert.deepEqual([p.search.status,p.search.goal,p.search.goalCell,p.search.qualifying,p.search.skipped,p.search.result],
    ['proposed',8,'Plan!D1',3,1,6]);
  assert.deepEqual(p.inputs,[{address:'Plan!A1',from:5,to:1}]);
  assert.deepEqual(p.outputs.map(t=>[t.address,t.after.value]),[[address,6],['Plan!D1',8]]);
  const checks=p.checks.steps[0].args.checks;
  assert.deepEqual(checks.slice(-2),[{address,expected:6},{address:'Plan!D1',expected:8}]);
  const actual=r.checkPlan(p.proposal,p.checks);
  assert.equal(actual.before.checks.failed,2);assert.equal(actual.after.checks.passed,4);
  assert.equal(r.call(tool,{...args,allow:['Plan!B1']}).search.status,'blocked');
  assert.equal(r.call('check_cells',{checks:[{address,expected:10}]}).ok,true);
});
test('Cross-sheet deadlines are explicit, typed and visible. A formatting or visibility change disqualifies the candidate',()=>{
  const r=open('8'),cross={...args,goalCell:"'Other'!$A$1"};
  const p=r.call(tool,cross);
  assert.equal(p.search.goalCell,'Other!A1');assert.equal(p.search.result,7);
  const hidden=open('8',{}, {...grant,sheets:['Plan']});
  assert.throws(()=>hidden.call(tool,cross),/visible worksheet/);
  assert.throws(()=>open('8',{},grant,'8',{A1:{numFmt:';;;'}}).call(tool,cross),/visible/);
  for(const goal of ['#REF!','TRUE','SECRET',''])assert.throws(()=>open(goal).call(tool,args),/same type/);
  for(const settings of [{hiddenCols:[3]},{styles:{D1:{numFmt:';;;'}}},{styles:{D1:{format:'time'}}}])
    assert.throws(()=>open('8',settings).call(tool,args),/same type|visible/);
  const masked=open('8',{rules:[{range:[3,0,3,0],rule:{type:'Formula',formula:'B1<5',format:{numFmt:';;;'}}}]});
  const answer=masked.call(tool,args);
  assert.equal(answer.search.skipped,1);assert.equal(answer.search.result,6);
  for(const goalCell of ['Plan!C1','Plan!A1','Plan!B1'])assert.throws(()=>r.call(tool,{...args,goalCell}),/separate/);
  for(const other of [{goal:0},{calendarGoal:'1900-02-29'}])assert.throws(()=>r.call(tool,{...args,...other}),/goalCell/);
});
test('Calendar and fixed-goal questions use the guarded tool and only the chosen sheet',()=>{
  const sheet=open('8',{styles:{C1:{format:'date'},D1:{format:'date'}}});
  const ask=q=>sheet.planQuestion(address,q);
  for(const q of ['Why did the date in C1 change?','Why was C1 delayed?','¿Por qué cambió la fecha de C1?','¿Por qué se retrasó C1?'])
    assert.deepEqual(ask(q),{tool:explain,args:{address,includeValues:true,includeCalendar:true}});
  for(const q of ['Can we get C1 back to at most the deadline in D1?','¿Cómo podemos recuperar como máximo la fecha límite en D1 en C1?']){
    const next=ask(q);assert.deepEqual(next,{tool,args:{...args,includeCalendar:true}});
    assert.equal(sheet.call(tool,next.args).search.result,7);
  }
  for(const t of ['1900-01-08','1900-01-08 06:00','30:00']){
    const next=ask('Restore C1 to at most '+t);
    assert.deepEqual(next,{tool,args:{address,relation:'at_most',includeCalendar:true,calendarGoal:t}});
  }
  assert.deepEqual(ask('Restore C1 to at most D1'),{tool,args});
  assert.throws(()=>ask('Restore C1 to at most Other!A1'),/selected sheet/);
  assert.throws(()=>ask('Restore C1 to at most =D1'));
});
