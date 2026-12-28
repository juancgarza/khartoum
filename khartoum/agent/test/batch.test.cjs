'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),{resolve}=require('node:path'),{tmpdir}=require('node:os');
const {spawnSync}=require('node:child_process');
const {open,replay,validateRecipe}=require('../api.cjs');
const {isolated}=require('../batch.cjs');
const batch=require('../../web/agent-batch.js');
const cli=resolve(__dirname,'../dist/khartoum.cjs');
const sample=name=>resolve(__dirname,'../../examples/'+name);
const xlsx=sample('Matinee.xlsx'),native=sample('Matinee.khartoum');
const verifyFile=sample('Matinee-Check.khrecipe.json');
const format='khartoum.recipe/v1';
function run(...args){
  const r=spawnSync(process.execPath,[cli,...args],{timeout:60000,encoding:'utf8'});
  if(r.error)throw r.error;
  return {...r,output:r.stdout?JSON.parse(r.stdout):null};
}
function temp(t){
  const dir=fs.mkdtempSync(resolve(tmpdir(),'kh-batch-'));
  t.after(()=>fs.rmSync(dir,{recursive:true,force:true}));
  return name=>resolve(dir,name);
}
const single=(tool,args)=>({format,steps:[{tool,args}]});
test('Fresh verification reads the immutable snapshot twice with private clocks and no additional path access',t=>{
  const file=temp(t)('completely-private.khartoum');
  const book={name:'Sales',index:0,sheets:[{name:'Data',rows:[['=NOW()','=RAND()','7','=C1*8']],styles:{}}]};
  fs.writeFileSync(file,JSON.stringify(book));
  const grant={tools:['read_range'],sheets:['Data']},events=[];
  const session=open(file,grant,{audit:e=>events.push(e),now:45678.123});
  const job=single('read_range',{range:'Data!A1:D1'});
  const original=replay(session,job);
  assert.equal(original.steps[0].result.cells[3].value,56);
  grant.tools[0]='apply';grant.sheets.length=0;
  fs.writeFileSync(file,'changed');
  const expected={identical:true,replays:1,steps:1};
  assert.deepEqual(session.verify(job,original),expected);
  assert.equal(events.length,2);
  assert.deepEqual(Object.keys(events[0]),['tool','ok','ms']);
  const modified=structuredClone(original);modified.steps[0].result.cells[3].value=0;
  assert.throws(()=>session.verify(job,modified),/different results at step 1/);
  fs.unlinkSync(file);
  assert.deepEqual(session.verify(job),expected);
  assert.deepEqual(replay(session,job),original);
  assert.throws(()=>session.verify(single('trace',{address:'Data!D1'})));
  assert.throws(()=>session.verify(single('preview_inputs',{edits:[{address:'Data!C1',value:2}],watch:['Data!D1']})));
});
test('Verify saves observations only after a fresh replay, without overwriting a recipe',t=>{
  const dir=temp(t),target=dir('today.json');
  const r=run('--verify','--recipe-out',target,'--sheet','Orders',xlsx,'capture_checks','Orders!C3:E3');
  assert.equal(r.status,0,r.stderr);assert.equal(r.output.captured,3);
  assert.deepEqual(r.output.verification,{identical:true,replays:1,steps:1});
  const job=JSON.parse(fs.readFileSync(target));
  assert.deepEqual(job,JSON.parse(fs.readFileSync(verifyFile)));
  assert.equal(run('--verify','--recipe-out',target,xlsx,'capture_checks','Orders!C3').status,1);
  assert.deepEqual(JSON.parse(fs.readFileSync(target)),job);
  const grouped=run('--verify','--recipe-out',dir('sales.json'),xlsx,'summarize','BoxOffice','Gross by Section');
  assert.equal(grouped.status,0,grouped.stderr);assert.equal(grouped.output.verification.identical,true);
  assert.equal(grouped.output.items[0].value,1050);
  assert.equal(run('--verify',xlsx,'tools').status,1);
  assert.equal(run('--verify',xlsx,'mcp').status,1);
  assert.equal(run('--verify','--plan-out',dir('plan.json'),xlsx,'preview_inputs','{}').status,1);
  assert(!fs.existsSync(dir('plan.json')));
});
test('Batch preflights the recipe and grants before opening files, never widening access',()=>{
  const job=JSON.parse(fs.readFileSync(verifyFile));
  assert.equal(validateRecipe(job,{tools:['check_cells']}).length,1);
  assert.throws(()=>validateRecipe(job,{tools:['unknown']}));
  assert.throws(()=>validateRecipe({...job,steps:[...job.steps,{tool:'preview_repairs'}]},{formulas:true}));
  for(const options of [
    ['--tools','read_range'],['--recipe-out','file'],['--model','untrusted'],['--steps','1'],
    ['--local-port','3333'],['--plan-out','file']
  ]){
    const r=run(...options,'batch',verifyFile,'private.xlsm');
    assert.equal(r.status,1);assert.equal(r.stdout,'');
    assert.doesNotMatch(r.stderr,/private|untrusted/);
  }
  assert.equal(run('--details',xlsx,'overview').status,1);
  assert.equal(run('batch',verifyFile).status,1);
  assert.equal(run('batch',verifyFile,...Array(129).fill(xlsx)).status,1);
  assert.equal(run('--require-pass','batch',sample('Matinee-Links.khrecipe.json'),'missing').status,1);
  assert.equal(run('--require-pass','batch',sample('Matinee.khrecipe.json'),xlsx).status,1);
});
test('Batch distinguishes missing files, mismatched workbooks, failed checks and success without leaking values',t=>{
  const dest=temp(t),bad=dest('sensitive.khartoum'),wrong=dest('other.khartoum'),edited=dest('private.khartoum');
  fs.writeFileSync(bad,'confidential');
  const data=JSON.parse(fs.readFileSync(native));
  data.sheets.find(s=>s.name==='Orders').rows[2][2]='9821';
  fs.writeFileSync(edited,JSON.stringify(data));
  fs.writeFileSync(wrong,JSON.stringify({name:'Wrong',index:0,sheets:[{name:'Empty',rows:[['99']],styles:{}}]}));
  const paths=[bad,wrong,dest('missing.xlsx'),native,edited,xlsx];
  const bytes=fs.readFileSync(edited);
  const result=run('--verify','--audit','--compact','--require-pass','--tools','check_cells','batch',verifyFile,...paths);
  assert.equal(result.status,1,result.stderr);
  assert.equal(result.stdout.trim().split('\n').length,1);
  const {totals,files}=result.output;
  assert.deepEqual(totals,{files:6,passed:2,review:1,observed:0,errors:3,verified:3,checked:9,failed:2});
  assert.deepEqual(files.map(f=>f.reason||f.status),['workbook','step','file','passed','review','passed']);
  assert.equal(files[1].step,1);assert.deepEqual(files.map(f=>f.index),[1,2,3,4,5,6]);
  assert.doesNotMatch(result.stderr+result.stdout,/missing|private|sensitive|9821|Matinee|Orders|\.khartoum|\.xlsx|confidential/);
  for(const line of result.stderr.trim().split('\n'))assert.deepEqual(Object.keys(JSON.parse(line)),['tool','ok','ms']);
  assert.deepEqual(fs.readFileSync(edited),bytes);
  const denial=run('--sheet','Matinee','batch',verifyFile,native);
  assert.equal(denial.status,1);assert.equal(denial.output.files[0].reason,'step');
  const diff=run('--details','--require-pass','batch',verifyFile,xlsx,edited);
  assert.equal(diff.status,2);
  assert.equal(diff.output.files[1].name,'private.khartoum');
  assert.deepEqual(diff.output.files[1].steps[0].issues,[{address:'Orders!C3'},{address:'Orders!E3'}]);
  assert(!diff.stdout.includes(dest('')));assert(!diff.stdout.includes('9821'));
  assert.equal(run('batch',verifyFile,edited).status,0);
});
test('Fresh results can still fail. Observation-only runs never claim to have passed checks',()=>{
  const job=sample('Continuity-Rules.khrecipe.json'),file=sample('Continuity.xlsx');
  const single=run('--verify','--require-pass',file,'run',job);
  assert.equal(single.status,2,single.stderr);
  assert.equal(single.output.verification.identical,true);assert.equal(single.output.checks.failed,4);
  const multi=run('--verify','--details','--require-pass','batch',job,file,sample('Continuity.khartoum'));
  assert.equal(multi.status,2,multi.stderr);
  const {files,totals}=multi.output;
  assert.equal(totals.verified,2);assert.equal(totals.review,2);assert.equal(totals.failed,8);
  assert.deepEqual(files[0].steps,files[1].steps);
  assert.equal(files[0].steps[0].affected,2);assert.equal(files[0].steps[1].issues[2].address,'Shows!G18');
  assert.doesNotMatch(multi.stdout,/600|F11\*|J9/);
  const sweep=run('--verify','batch',sample('Projector.khrecipe.json'),sample('Projector.xlsx'));
  assert.equal(sweep.status,0,sweep.stderr);assert.equal(sweep.output.totals.observed,1);
  assert.equal(sweep.output.totals.passed,0);assert.equal(sweep.output.totals.verified,1);
});
test('Fresh disagreement cannot be reported as success. Worker timeout releases the reader.',async()=>{
  let id=0;
  const session=()=>({recipes:{validate:j=>j.steps,receipt:steps=>({steps})},call:()=>++id});
  const job=single('overview',{});
  assert.deepEqual(batch.run(session,job,{index:2,verify:true}),{index:2,status:'error',reason:'changed',step:1});
  const timeout=await isolated(cli,{kind:'workbook',data:{source:Buffer.alloc(1),name:'A',kind:'xlsx'},
    options:{index:5},job,grant:{}},null,1);
  assert.deepEqual(timeout,{index:5,status:'error',reason:'timeout'});
});

test('Saved Excel checks enforce current values and never give credit for a suggested date setting',t=>{
  const input=sample('Premiere.xlsx'),copy=sample('Premiere-Reviewed.xlsx');
  const file=temp(t)('saved.json'),job=sample('Excel-Review.khrecipe.json');
  const runOne=run('--require-pass','--verify','--recipe-out',file,input,'check_excel','{"suggestDates":true,"limit":6}');
  assert.equal(runOne.status,2,runOne.stderr);
  assert.equal(runOne.output.ok,false);assert.equal(runOne.output.failed,26);
  assert.equal(runOne.output.verification.identical,true);
  assert.deepEqual(JSON.parse(fs.readFileSync(file)),JSON.parse(fs.readFileSync(job)));
  const pair=run('--tools','check_excel','--verify','--require-pass','batch',file,input,copy);
  assert.equal(pair.status,2,pair.stderr);
  assert.deepEqual(pair.output.totals,{files:2,passed:1,review:1,observed:0,errors:0,verified:2,checked:56,failed:26});
  const [a,b]=pair.output.files.map(f=>f.steps[0]);
  assert.equal(a.excel.matched,2);assert.equal(a.excel.suggestion.matched,28);
  assert.equal(b.excel.matched,28);assert.equal(b.excel.suggestion,null);
  assert.doesNotMatch(pair.stdout,/Gira|Premiere|abril|March|\.xlsx|Listo|TEXT/);
  const details=run('--details','batch',job,input);
  assert.equal(details.status,0,details.stderr);
  assert.equal(details.output.files[0].steps[0].issues.length,6);
  assert.equal(details.output.files[0].steps[0].exceptions,26);
  assert.doesNotMatch(details.stdout,/abril|March|Listo|TEXT/);
  assert.equal(run('--require-pass',copy,'check_excel').status,0);
  for(const detail of ['{"requireMatch":false}','{"dateOrder":"DMY"}','{"calendar":"es"}'])
    assert.equal(run('--require-pass',input,'check_excel',detail).status,1);
  const advisory=open(input,{tools:['check_excel']});
  const result=replay(advisory,single('check_excel',{suggestDates:true}));
  assert.equal(result.checks,undefined);assert.equal(result.steps[0].result.dateReview.suggestion.matched,28);
  assert.deepEqual(advisory.verify(single('check_excel',{suggestDates:true}),result),{identical:true,steps:1,replays:1});
});

test('Reconciliation checks both sources against the grant and reports all failures across files',t=>{
  const file=sample('Turnstile.xlsx'),fixed=sample('Turnstile-Reviewed.xlsx'),recipe=sample('Turnstile.khrecipe.json');
  const job=JSON.parse(fs.readFileSync(recipe));
  const target=temp(t)('repeat.json'),args=['--tools','reconcile_tables','--verify','--require-pass'];
  const command=run(...args,'--recipe-out',target,file,'reconcile_tables',JSON.stringify(job.steps[0].args));
  assert.equal(command.status,2,command.stderr);
  assert.deepEqual([command.output.passed,command.output.failed,command.output.repeated],[8,2,1]);
  assert.deepEqual(JSON.parse(fs.readFileSync(target)),job);
  assert.equal(run(...args,'--sheet','Box',file,'run',recipe).status,1);
  assert.equal(run(...args,'--sheet','Bank',file,'run',recipe).status,1);
  assert.equal(run(...args,'--sheet','Bank','--sheet','Box',fixed,'run',recipe).status,0);
  for(const options of [[],['--details']]){
    const result=run(...options,...args,'batch',recipe,file,fixed);
    assert.equal(result.status,2,result.stderr);
    assert.deepEqual(result.output.totals,{files:2,passed:1,review:1,observed:0,errors:0,verified:2,checked:20,failed:2});
    const step=result.output.files[0].steps[0];
    assert.equal(step.groups.difference,2);assert.equal(step.repeated,1);
    if(options.length)assert.deepEqual(step.issues.map(issue=>issue.address),['Box!F12','Box!F15']);
    else assert.doesNotMatch(result.stdout,/Box!|Turnstile/);
    assert.doesNotMatch(result.stdout,/4459|432|Rialto|Arcade|384/);
  }
});
