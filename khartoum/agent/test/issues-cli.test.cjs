'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),{resolve}=require('node:path'),{tmpdir}=require('node:os');
const {spawnSync}=require('node:child_process');
const cli=resolve(__dirname,'../dist/khartoum.cjs'),tool='trace_issues',grant=['--formulas','--tools',tool];
const file=suffix=>resolve(__dirname,'../../examples/Intermission'+suffix);
const source=file('.xlsx'),clean=file('-Reviewed.xlsx'),checks=file('.khrecipe.json'),plan=file('.khplan.json');
function run(status,...args){
  const r=spawnSync(process.execPath,[cli,...args],{timeout:45000,encoding:'utf8'});
  if(r.error)throw r.error;
  assert.equal(r.status,status,r.stderr+'\n'+r.stdout.slice(0,600));
  if(status===1){assert(!r.stdout);return JSON.parse(r.stderr).error}
  return JSON.parse(r.stdout);
}
test('A command can record a scoped trace and replay it without revealing values',t=>{
  const dir=fs.mkdtempSync(resolve(tmpdir(),'kh-issues-'));
  t.after(()=>fs.rmSync(dir,{recursive:true,force:true}));
  const target='Statement!E5',saved=resolve(dir,'trace.json'),before=fs.readFileSync(source);
  assert.match(run(1,source,tool),/--formulas/);
  assert.match(run(1,'--formulas','--tools','overview',source,tool),/tool|session|access/i);
  const trace=run(0,...grant,'--recipe-out',saved,'--verify',source,tool,target);
  assert(trace.verification.identical);assert.equal(trace.total,4);
  assert(trace.items.every(i=>i.path.at(-1)===target));
  assert.deepEqual(JSON.parse(fs.readFileSync(saved)).steps,[{tool,args:{address:target}}]);
  const replay=run(0,...grant,'--verify',source,'run',saved);
  assert.deepEqual(replay.steps[0].result.items,trace.items);
  assert.doesNotMatch(JSON.stringify(replay),/4380|=ROUND|Shows!D4|Intermission/);
  assert.match(run(1,...grant,'--require-pass',source,tool,target),/overview/);
  assert.deepEqual(fs.readFileSync(source),before);
});
test('English and Spanish requests use only the selected worksheet',()=>{
  for(const q of ['Why is E5 an error?','¿De dónde viene el error en E5?']){
    const answer=run(0,...grant,'--sheet','Statement',source,'question','Statement!A1',q);
    assert.deepEqual(answer.command,{tool,args:{sheet:'Statement',address:'Statement!E5'}});
    assert(answer.partial);assert.doesNotMatch(JSON.stringify(answer),/Shows|4380|=ROUND/);
  }
});
test('Passing a zero-error check and a separate expected receipt is required for this proposal',()=>{
  const before=fs.readFileSync(source);
  const bad=run(2,...grant,'--require-pass',source,tool);
  assert.equal(bad.failed,13);assert.equal(bad.ok,false);
  const ok=run(0,...grant,'--require-pass',clean,tool);
  assert.equal(ok.failed,0);assert.equal(ok.ok,true);
  const review=run(0,'--formulas','--tools','trace_issues,preview_inputs,check_cells','--require-pass','--verify',source,'review',plan,checks);
  assert.equal(review.before.failed,14);assert.equal(review.after.passed,72);
  assert(review.verification.identical);
  assert.doesNotMatch(JSON.stringify(review),/4380|Shows|Statement|Intermission/);
  assert.deepEqual(fs.readFileSync(source),before);
});
test('In batch, addresses require --details. The gate counts problems, including shared ones, exactly once',()=>{
  const all=['--formulas','--tools','trace_issues,check_cells','--require-pass','--verify','batch',checks,source,clean];
  const plain=run(2,...all);
  assert.deepEqual(plain.totals,{files:2,passed:1,review:1,observed:0,errors:0,verified:2,checked:144,failed:14});
  assert.equal(plain.files[0].steps[0].trace.shared,5);
  assert.doesNotMatch(JSON.stringify(plain),/4380|Shows|Statement|Intermission/);
  const full=run(2,'--details',...all),step=full.files[0].steps[0];
  assert.equal(step.failed,13);assert.equal(step.exceptions,2);
  assert.deepEqual(step.issues.map(i=>i.address),['Shows!D6','Shows!D11']);
  assert.doesNotMatch(JSON.stringify(full),/4380|=ROUND/);
});
test('Investigation, adaptive replay, batch redaction, shortlisted inputs and independent review in the extracted CLI',t=>{
  const dir=fs.mkdtempSync(resolve(tmpdir(),'kh-investigate-'));
  t.after(()=>fs.rmSync(dir,{recursive:true,force:true}));
  const saved=resolve(dir,'investigate.json'),proposal=resolve(dir,'edit.json'),expected=resolve(dir,'check.json');
  const access=['--formulas','--tools','investigate,trace_issues,check_links,check_excel,inspect_spill','--verify'];
  const result=run(0,...access,'--recipe-out',saved,source,'investigate','Statement!E5');
  assert(result.verification.identical);assert.equal(result.lead,'input');assert.equal(result.steps,4);
  const after=run(0,...access,clean,'run',saved);
  assert(after.verification.identical);assert.equal(after.steps[0].result.lead,'none');
  const job=run(0,...access,'batch',saved,source,clean);
  assert.deepEqual(job.files.map(v=>v.steps[0].investigation.lead),['input','none']);
  assert.equal(job.totals.verified,2);assert(!/Shows|Statement|4380|Intermission/.test(JSON.stringify(job)));
  const narrow=run(0,'--formulas','--tools','investigate,trace_issues',source,'investigate');
  assert.equal(narrow.status,'limited');assert.equal(narrow.original,null);
  const options=['--formulas','--verify','--tools','preview_recovery,trace_issues,preview_inputs,check_cells'];
  const test=values=>JSON.stringify({input:'Shows!D4',values,checks:[{address:'Statement!E5',expected:4380}]});
  const targets=['--plan-out',proposal,'--recipe-out',expected,source,'preview_recovery'];
  assert.match(run(1,...options,...targets,test([19,20])),/No changed proposal/);
  for(const p of [proposal,expected])assert(!fs.existsSync(p));
  const receipt=run(0,...options,...targets,test([17,18,19]));
  assert(receipt.verification.identical);assert.equal(receipt.search.matches,1);
  assert.deepEqual(fs.readFileSync(proposal),fs.readFileSync(plan));
  assert.deepEqual(fs.readFileSync(expected),fs.readFileSync(checks));
  const review=run(0,...options,'--require-pass',source,'review',proposal,expected);
  assert.equal(review.after.passed,72);
});
