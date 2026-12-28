'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs');
const {resolve}=require('node:path'),create=require('../dist/workbook.cjs');
const examples=process.env.KH_EXAMPLES||resolve(__dirname,'../../examples');
const now=46383.25,tool='preview_recovery',tools=[tool,'trace_issues','preview_inputs','check_cells'];
const grant={formulas:true,tools};
const args={input:'Shows!D4',values:[17,18,19],checks:[{address:'Statement!E5',expected:4380}]};
const file=name=>fs.readFileSync(resolve(examples,'Intermission.'+name));
function sample(kind='xlsx',access=grant){
  return create().openWorkbook(file(kind),kind,'Intermission',access,now);
}
function ledger(extra={},formulas=['=6/A1','=9/A1','=B1+C1']){
  const sheet={name:'A',rows:[['0',...formulas,'33','PRIVATE']],styles:{},...extra};
  return create().openWorkbook(Buffer.from(JSON.stringify({name:'Book',index:0,sheets:[sheet]})),'khartoum','Book',grant,now);
}
function tryList(r,values,expected=5,extra={}){
  return r.call(tool,{input:'A!A1',values,checks:[{address:'A!D1',expected}],...extra});
}
test('A shared input needs a unique match on the receipt and a second clean calculation. A plausible wrong value clears all errors',()=>{
  for(const kind of ['xlsx','khartoum']){
    const session=sample(kind),before=session.call('trace_issues');
    const r=session.call(tool,args);
    assert.equal(r.search.status,'proposed');assert.equal(r.search.starts,4);
    assert.deepEqual(r.search.rows.map(t=>[t.remaining,t.introduced,t.passed,t.status]),
      [[0,0,0,'mismatch'],[0,0,1,'match'],[0,0,0,'mismatch']]);
    assert(!r.search.rows.some(t=>'results' in t));
    assert.deepEqual(r.proposal,JSON.parse(file('khplan.json')));
    assert.deepEqual(r.checks,JSON.parse(file('khrecipe.json')));
    const review=session.checkPlan(r.proposal,r.checks);
    assert.deepEqual(review.after.checks,{ok:true,checked:72,passed:72,failed:0});assert.equal(review.before.checks.failed,14);
    const flipped=session.call(tool,{...args,values:[19,17,18],includeResults:true});
    assert.equal(flipped.search.rows[2].results[0],4380);assert.notEqual(flipped.search.rows[1].results[0],4380);
    assert.deepEqual(flipped.proposal,r.proposal);assert.deepEqual(session.call('trace_issues'),before);
    assert.deepEqual(sample(kind).call(tool,args),r);
    assert.throws(()=>session.recipes.validate({format:'khartoum.recipe/v1',steps:[{tool,args}]}),/unavailable/);
  }
});
test('Ambiguity requires another independent checkpoint. Missing and wrong results are never guessed',()=>{
  const r=ledger({},['=6/A1','=9/A1','=ABS(B1+C1)']);
  const tie=tryList(r,[-3,2,3]);
  assert.equal(tie.search.status,'ambiguous');assert.equal(tie.search.matches,2);
  assert.equal(tie.proposal,null);assert.equal(tie.checks,null);
  const solved=tryList(r,[-3,2,3],5,{checks:[{address:'A!D1',expected:5},{address:'A!C1',expected:-3}]});
  assert.equal(solved.proposal.edits[0].to,-3);
  const wrong=tryList(r,[6,7]);
  assert.equal(wrong.search.status,'unresolved');assert.equal(wrong.proposal,null);
  assert.deepEqual(wrong.inputs,[]);
});
test('An edit that moves an error, hides a value or fails validation is never a solution',()=>{
  const r=ledger({},['=6/A1','=9/A1','=B1+C1','=IF(A1=3,1/0,1)']);
  const moved=tryList(r,[2,3]);
  assert.equal(moved.search.status,'unresolved');assert.equal(moved.search.rows[1].introduced,1);
  assert.equal(moved.search.rows[1].passed,1);assert(!moved.proposal);
  const validated=ledger({validations:[{kind:'list',range:[0,0,0,0],options:['0','3'],allowBlank:false}]});
  const limited=tryList(validated,[2,3]);
  assert.equal(limited.search.status,'incomplete');assert.equal(limited.proposal,null);
  assert.deepEqual(limited.search.rows[0],{value:2,status:'unavailable'});
  const masked=ledger({styles:{D1:{numFmt:';;;'}}});
  assert(!tryList(masked,[2,3]).proposal);
  assert.throws(()=>tryList(ledger({hiddenCols:[3]}),[2,3]),/visible/);
  const injected=tryList(ledger({},['=6/A1','=9/A1','=IF(A1=3,"PRIVATE",B1+C1)']),[2,3],5,{includeResults:true});
  assert.equal(injected.search.rows[1].results[0],null);
  assert(!JSON.stringify(injected).includes('PRIVATE'));
});
test('Scope, exact input candidates, independent outputs and permissions are mandatory',()=>{
  for(const key of tools.slice(1))assert.throws(()=>sample('xlsx',{formulas:true,tools:tools.filter(t=>t!==key)}),/Grant/);
  assert.throws(()=>sample('xlsx',{tools}),/formula access/);
  const narrow=sample('xlsx',{...grant,sheets:['Shows']});
  assert.throws(()=>narrow.call(tool,args),/visible/);
  const r=ledger();
  for(const values of [[],[3],[3,3],[true,1],[3,Infinity],[3,'2'],Array(9).fill(0)])assert.throws(()=>tryList(r,values));
  for(const extra of [{input:'A!E1'},{input:'A!B1'},{checks:[]},{checks:[{address:'A!E1',expected:33}]},
    {checks:[{address:'A!D1',expected:5},{address:'A!$D$1',expected:5}]},{apply:true},{formulas:true}])
    assert.throws(()=>tryList(r,[2,3],5,extra));
});

function changedBooking(rate=17,unrelated=false){
  const {zipSync,unzipSync,strFromU8,strToU8}=require('fflate');
  const parts=unzipSync(fs.readFileSync(resolve(examples,'Intermission-Reviewed.xlsx')));
  const key='xl/worksheets/sheet2.xml';
  const original=strFromU8(parts[key]);
  parts[key]=strToU8(original.replace(/(<c r="D4"[^>]*><v>)18(<\/v>)/,(_,a,b)=>a+rate+b));
  if(unrelated){
    const other='xl/worksheets/sheet1.xml';
    const src=strFromU8(parts[other]),edited=src.replace(/(<c r="A11"[^>]*>.*?<\/f><v>)[^<]+/,m=>m.slice(0,m.lastIndexOf('>')+1)+'99999');
    assert.notEqual(src,edited);parts[other]=strToU8(edited);
  }
  return create().openWorkbook(Buffer.from(zipSync(parts)),'xlsx','Slip',
    {formulas:true,tools:[...tools,'investigate','check_excel','check_links']},now);
}
test('Plausible numbers can be wrong. A silent recovery must restore every visible saved answer and match the independent receipt',()=>{
  const r=changedBooking(),report=r.call('investigate',{address:'Statement!E5'});
  assert.equal(report.lead,'saved_input');
  assert.equal(report.trail[0].result.issues,0);
  const saved=report.trail.find(s=>s.action==='differences').result;
  assert.deepEqual(saved.inputs,[{address:'Shows!D4',starts:4}]);
  assert.equal(saved.checked,16);assert(saved.issues>=10);
  const session=r.call('trace_issues',{basis:'saved',includeInputs:true});
  assert.deepEqual(session.inputs,saved.inputs);
  assert(!/ROUND|4380/.test(JSON.stringify(report)));
  assert.throws(()=>r.call(tool,args),/affected/);
  const request={...args,basis:'saved',includeResults:true};
  const proof=r.call(tool,request);
  assert.equal(proof.search.status,'proposed');assert.equal(proof.search.initial,0);
  assert.deepEqual(proof.search.rows.map(v=>v.remaining),[0,0,0]);
  assert.deepEqual(proof.search.rows.map(v=>v.different),[saved.issues,0,saved.issues]);
  assert.deepEqual(proof.proposal.edits,[{address:args.input,from:17,to:18}]);
  assert.deepEqual(proof.checks.steps.map(s=>s.tool),['trace_issues','trace_issues','check_cells']);
  const checked=r.checkPlan(proof.proposal,proof.checks);
  assert.equal(checked.after.checks.passed,88);assert.equal(checked.before.checks.failed,saved.issues+1);
  assert.deepEqual(r.call('investigate',{address:'Statement!E5'}),report);
  const wrong=proof.search.rows[2].results[0];
  const wouldFit=r.call(tool,{...request,checks:[{address:'Statement!E5',expected:wrong}]});
  assert.deepEqual([wouldFit.search.rows[2].status,wouldFit.search.rows[2].passed,wouldFit.proposal],['different',1,null]);
  const separate=changedBooking(17,true).call(tool,request);
  assert.equal(separate.search.rows[1].different,1);assert.equal(separate.proposal,null);
  assert.throws(()=>changedBooking(18).call(tool,request),/failed checkpoint/);
  assert.throws(()=>sample('khartoum').call(tool,request),/original Excel/);
});
test('Absolute tolerances are carried through into the reviewed checks. Already-satisfied and unrelated checkpoints do not count',()=>{
  const r=changedBooking(),request={...args,basis:'saved'};
  const measure=(expected,tolerance)=>r.call(tool,{...request,checks:[{address:'Statement!E5',expected,tolerance}]});
  assert(!measure(4380.01,0).proposal);
  const result=measure(4380.01,0.02);
  assert(result.proposal);assert.equal(result.checks.steps[2].args.checks[0].tolerance,0.02);
  assert(r.checkPlan(result.proposal,result.checks).after.checks.ok);
  assert.throws(()=>measure(4380,10000),/failed checkpoint/);
  assert.throws(()=>measure(4380,-1),/Invalid arguments/);
  assert.throws(()=>r.call(tool,{...request,checks:[{address:'Statement!A11',expected:432}]}),/failed checkpoint/);
});

test('Running balances count a shared factor read directly on consecutive lines, never a later unrelated factor',()=>{
  const r=ledger({},['=9/A1','=B1+6/A1','=C1+1']);
  const scan=r.call('trace_issues',{includeInputs:true});
  assert.deepEqual(scan.inputs,[{address:'A!A1',starts:1,reads:2}]);assert.equal(scan.starts,1);
  const proof=tryList(r,[2,3],6);
  assert.equal(proof.search.reads,2);assert.equal(proof.proposal.edits[0].to,3);
  assert(r.checkPlan(proof.proposal,proof.checks).after.checks.ok);
  const onlyDownstream=ledger({},['=1/0','=A1+B1','=A1+C1']);
  assert.deepEqual(onlyDownstream.call('trace_issues',{includeInputs:true}).inputs,[]);
  const repeated=ledger({},['=(A1+A1)/A1','=B1+1','=C1+B1']);
  assert.deepEqual(repeated.call('trace_issues',{includeInputs:true}).inputs,[]);
});
function serialBook(format,date1904=false,overrides={}){
  const sheet={name:'A',rows:[['0','=30/A1','=60/A1','=B1+C1']],styles:{A1:{format},D1:{format}},...overrides};
  const bytes=Buffer.from(JSON.stringify({name:'Days',date1904,index:0,sheets:[sheet]}));
  return create().openWorkbook(bytes,'khartoum','Days',grant,now);
}
test('Date and time trials bind both the calendar type and workbook epoch to the proposal and exact receipt',()=>{
  for(const date1904 of [false,true])for(const format of ['date','datetime','time','duration']){
    const resultType=['date','datetime'].includes(format)?'date':'time';
    const calendar={resultType,dateSystem:date1904?'1904':'1900'};
    const r=serialBook(format,date1904),input='A!A1';
    const scan=r.call('trace_issues',{includeInputs:true});
    assert.deepEqual(scan.inputs,[{address:input,starts:2,calendar}]);
    const values=resultType==='date'?[59,60,61]:[0.25,0.5,0.75],expected=90/values[1];
    assert.throws(()=>tryList(r,values,expected),/date system/);
    assert.throws(()=>tryList(r,values,expected,{calendar:{...calendar,dateSystem:date1904?'1900':'1904'}}),/date system/);
    const out=tryList(r,values,expected,{calendar,includeResults:true});
    assert.deepEqual(out.search.calendar,calendar);assert.equal(out.search.rows[1].results[0],expected);
    assert.deepEqual(out.proposal.edits,[{address:input,from:0,to:values[1],calendar}]);
    const direct=r.call('preview_inputs',{edits:[{address:input,value:values[1],calendar}],watch:['A!D1']});
    assert.deepEqual(direct.proposal,out.proposal);
    assert(r.checkPlan(out.proposal,out.checks).after.checks.ok);
    const other=serialBook(format,!date1904);
    assert.throws(()=>other.checkPlan(out.proposal,out.checks),/date system/);
    const altered=structuredClone(out.proposal);
    delete altered.edits[0].calendar;
    assert.throws(()=>r.checkPlan(altered,out.checks),/date system/);
    if(resultType==='date'){
      const blocked=tryList(r,[-1,60],expected,{calendar});
      assert.equal(blocked.search.status,'incomplete');assert.equal(blocked.proposal,null);
    }
  }
  const calendar={resultType:'date',dateSystem:'1900'};
  assert.throws(()=>tryList(ledger(),[2,3],5,{calendar}),/date system/);
  assert.deepEqual(serialBook('date',false,{hideZeros:true}).call('trace_issues',{includeInputs:true}).inputs,[]);
  assert.deepEqual(serialBook('date',false,{hiddenCols:[0]}).call('trace_issues',{includeInputs:true}).inputs,[]);
});
