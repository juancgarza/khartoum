'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),{resolve}=require('node:path'),{tmpdir}=require('node:os');
const {spawnSync}=require('node:child_process');
const {open}=require('../api.cjs');
const cli=resolve(__dirname,'../dist/khartoum.cjs');
const sample=name=>resolve(__dirname,'../../examples/'+name);
const data=name=>JSON.parse(fs.readFileSync(sample(name)));
const sale=sample('Turnstile.xlsx'),plan=data('Turnstile.khplan.json'),recipe=data('Turnstile.khrecipe.json');
const repairs=data('Continuity.khplan.json'),rules=data('Continuity-Rules.khrecipe.json');
const checks=(...checks)=>({format:recipe.format,steps:[{tool:'check_cells',args:{checks}}]});
const run=(...args)=>{
  const r=spawnSync(process.execPath,[cli,...args],{encoding:'utf8',timeout:60000});
  if(r.error)throw r.error;
  return {...r,data:r.stdout?JSON.parse(r.stdout):null};
};
function temp(t){
  const dir=fs.mkdtempSync(resolve(tmpdir(),'kh-review-'));
  t.after(()=>fs.rmSync(dir,{recursive:true,force:true}));
  return (name,value)=>{
    const file=resolve(dir,name);fs.writeFileSync(file,JSON.stringify(value));return file;
  };
}
test('A review uses one frozen snapshot, two independent calculations and an optional fresh replay',t=>{
  const source=JSON.parse(fs.readFileSync(sample('Turnstile.khartoum')));
  const file=temp(t)('Turnstile.khartoum',source);
  const grant={tools:['read_range','preview_inputs','reconcile_tables'],sheets:['Box','Bank']};
  const events=[],session=open(file,grant,{audit:e=>events.push(e)});
  fs.unlinkSync(file);grant.sheets.length=0;grant.tools.push('check_cells');
  const record=()=>session.call('read_range',{range:'Box!D12:D15'});
  const prev=record(),first=session.review(plan,recipe,{verify:true});
  assert.equal(first.format,'khartoum.review/v1');
  assert.deepEqual(first.before,{checked:10,passed:8,failed:2,ok:false});
  assert.deepEqual(first.after,{checked:10,passed:10,failed:0,ok:true});
  assert.equal(first.steps[0].before.groups.difference,2);
  assert.deepEqual(first.verification,{identical:true,steps:1,replays:1});
  assert.equal(first.kind,'inputs');assert.equal(first.edits,2);
  assert.doesNotMatch(JSON.stringify(first),/Box!|Bank!|Turnstile|4459|[Ee]xpected|formula-repairs/);
  assert.deepEqual(events.map(row=>row.tool),['read_range','review','review']);
  first.steps[0].before.groups.matched=99;
  const next=session.review(plan,recipe,{details:true});
  assert.deepEqual(next.steps[0].before.issues.map(e=>e.address),['Box!F12','Box!F15']);
  assert.equal(next.steps[0].before.groups.matched,8);assert.deepEqual(record(),prev);
  assert.throws(()=>session.review(plan,checks({address:'Box!D12',expected:18})),/unavailable/);
  assert(!session.tools().some(x=>x.name==='review'||x.name==='checkPlan'));
  for(const cmd of ['review','checkPlan','apply'])assert.throws(()=>session.call(cmd,{plan,recipe}),/unavailable/);
});
test('The recipe and proposal must pass their own grants and validation on the same workbook',()=>{
  assert.throws(()=>open(sale,{sheets:['Box']}).review(plan,recipe),/permitted worksheet/);
  assert.throws(()=>open(sale,{tools:['reconcile_tables']}).review(plan,recipe),/preview_inputs/);
  const reader=open(sale);
  const same=structuredClone(plan);
  same.edits[0].from=12;
  for(const p of [null,[],same,{...plan,workbook:'Secret'},{...plan,edits:[]},{...plan,watch:[]},
    {...plan,edits:[{...plan.edits[0],to:'=D12'}]},{...plan,apply:true},{...plan,checks:recipe}]){
    assert.throws(()=>reader.review(p,recipe));
  }
  for(const step of [{tool:'overview'},{tool:'check_excel'},{tool:'read_range',args:{range:'Box!D12'}},
    {tool:'preview_inputs'},{tool:'review'},{tool:'apply'}]){
    assert.throws(()=>reader.review(plan,{...recipe,steps:[...recipe.steps,step]}),/observation|unavailable/);
  }
  const edit={tool:'check_excel',args:{requireMatch:true,suggestDates:true}};
  const results=reader.review(plan,{...recipe,steps:[edit]},{details:true,verify:true});
  assert(results.before.ok);assert(!results.after.ok);assert(results.after.failed>=2);
  assert.equal(results.after.checked,results.before.checked);
  assert(results.steps[0].after.issues.some(row=>row.address==='Box!F12'));
  assert.doesNotMatch(JSON.stringify(results),/4459|Arcade|Rialto/);
});
test('Repairs use live formula patterns, the trial formulas and rule positions, with no private formulas in the output',()=>{
  const file=sample('Continuity.xlsx');
  assert.throws(()=>open(file).review(repairs,rules),/preview_repairs/);
  const session=open(file,{formulas:true,sheets:['Shows'],tools:['preview_repairs','check_table','audit_formulas']});
  const bad=structuredClone(repairs);bad.edits[1].to='=1+1';
  assert.throws(()=>session.review(bad,rules),/no longer matches/);
  const r=session.review(repairs,rules,{verify:true,details:true});
  assert.deepEqual([r.kind,r.edits,r.before.passed,r.before.checked,r.after.passed,r.after.checked],['formulas',3,2,6,6,6]);
  assert.equal(r.steps[0].fixed.length,3);assert.deepEqual(r.steps[0].regressed,[]);
  assert.equal(r.steps[1].before.exceptions,3);assert.equal(r.steps[1].after.failed,0);
  assert.doesNotMatch(JSON.stringify(r),/=[A-Z]|suggested|neighbor|source|actual/);
  assert.equal(session.call('audit_formulas',{range:'Shows!D9:G20'}).total,3);
});
test('A filtered-out exception cannot turn into a passing proposal',t=>{
  const file=temp(t)('Filtered.khartoum',{name:'Filtered',index:0,sheets:[{
    name:'Data',styles:{},rows:[['Count','Visible'],['1','=A2'],['1','=A3']],filters:[{x:1,include:['1']}]
  }]});
  const reader=open(file);
  const {proposal}=reader.call('preview_inputs',{edits:[{address:'Data!A2',value:2}],watch:['Data!B3']});
  const checks={format:recipe.format,steps:[{tool:'check_table',args:{range:'Data!A1:B3',visibleOnly:true,rules:[{field:'Count',rule:'maximum',value:1}]}}]};
  assert.throws(()=>reader.review(proposal,checks),/changes which rows are visible/);
  assert.equal(reader.call('read_range',{range:'Data!B2'}).cells[0].value,1);
});
test('The CLI scores the trial, reports both gains and regressions, and rejects output and model flags',t=>{
  const file=sample('Turnstile.khplan.json'),job=sample('Turnstile.khrecipe.json');
  const before=[sale,file,job].map(f=>fs.readFileSync(f));
  const good=run('--tools','preview_inputs,reconcile_tables','--sheet','Box','--sheet','Bank',
    '--require-pass','--verify','--audit','--compact',sale,'review',file,job);
  assert.equal(good.status,0,good.stderr);assert(good.data.after.ok);assert(good.data.verification.identical);
  assert.equal(good.stderr.trim().split('\n').length,2);assert.doesNotMatch(good.stdout+good.stderr,/Box!|Bank!|4459|Turnstile/);
  const test=temp(t)('signed.json',checks({address:'Box!D12',expected:14},{address:'Box!D15',expected:18}));
  const mixed=run('--details','--verify','--require-pass',sale,'review',file,test);
  assert.equal(mixed.status,2,mixed.stderr);
  const [step]=mixed.data.steps;
  assert.deepEqual(step.fixed,[2]);assert.deepEqual(step.regressed,[1]);
  assert.equal(step.after.issues[0].address,'Box!D12');assert.equal(step.before.issues[0].address,'Box!D15');
  assert.doesNotMatch(mixed.stdout,/actual|expected|4459/);
  assert.equal(run(sale,'review',file,test).status,0);
  for(const parts of [['--plan-out',file],['--recipe-out',job],['--model','dummy'],['--tools','preview_inputs']]){
    const fail=run(...parts,sale,'review',file,job);assert.equal(fail.status,1);assert(!fail.stdout);
  }
  for(const [i,f] of [sale,file,job].entries())assert.deepEqual(fs.readFileSync(f),before[i]);
});
