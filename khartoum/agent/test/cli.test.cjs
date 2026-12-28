'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),{resolve}=require('node:path'),{tmpdir}=require('node:os');
const {spawnSync}=require('node:child_process');
const cli=resolve(__dirname,'../dist/khartoum.cjs'),file=resolve(__dirname,'../../examples/Matinee.xlsx');
const {open,replay}=require('../api.cjs');
function run(...args){
  const result=spawnSync(process.execPath,[cli,...args],{encoding:'utf8',timeout:30000});
  if(result.error)throw result.error;
  return result;
}
test('The CLI can create a new proposal only at an operator-selected path',t=>{
  const dir=fs.mkdtempSync(resolve(tmpdir(),'kh-agent-'));
  t.after(()=>fs.rmSync(dir,{recursive:true,force:true}));
  const plan=resolve(dir,'test.khplan.json'),before=fs.readFileSync(file);
  const opts=['--sheet','Orders','--audit','--plan-out',plan,file,'goal_seek',
    JSON.stringify({input:'Orders!C3',output:'Orders!E3',goal:120})];
  const result=run(...opts);
  assert.equal(result.status,0,result.stderr);
  const log=JSON.parse(result.stderr);
  assert.deepEqual(Object.keys(log),['tool','ok','ms']);assert.equal(log.tool,'goal_seek');
  const proposal=JSON.parse(fs.readFileSync(plan,'utf8'));
  assert.deepEqual(JSON.parse(result.stdout).proposal,proposal);
  assert.equal(proposal.edits[0].to,5);
  if(process.platform!=='win32')assert.equal(fs.statSync(plan).mode&0o077,0);
  fs.writeFileSync(plan,'existing');
  assert.match(run(...opts).stderr,/already exists/);
  assert.equal(fs.readFileSync(plan,'utf8'),'existing');
  assert.deepEqual(fs.readFileSync(file),before);
  const invalid=resolve(dir,'not-a-workbook.khartoum');
  fs.writeFileSync(invalid,'Private identifiers');
  const error=run(invalid);
  assert.equal(error.status,1);assert.equal(error.stdout,'');
  assert.doesNotMatch(error.stderr,/Private identifiers|not-a-workbook|at .+\.cjs/);
  assert.equal(run('--plan-out',plan,file,'mcp').status,1);
});
test('Recipes contain observations, inherit narrower grants and cannot replay a proposal',()=>{
  const job={format:'khartoum.recipe/v1',steps:[
    {tool:'overview'},{tool:'column_profile',args:{table:'BoxOffice'}},
    {tool:'read_range',args:{range:'Orders!C3:E3'}}
  ]};
  const selected=open(file,{sheets:['Orders']});
  const proof=replay(selected,job);
  assert.equal(proof.steps[1].result.columns[2].total,95);
  assert.deepEqual(proof.steps[2].result.cells.map(c=>c.value),[2,24,48]);
  assert.throws(()=>replay(open(file,{tools:['overview']}),job));
  assert.throws(()=>replay(selected,{...job,grant:{sheets:['Matinee']}}));
  assert.throws(()=>replay(selected,{...job,steps:[{tool:'goal_seek'}]}));
  assert.throws(()=>replay(selected,{...job,steps:[{tool:'read_range',args:{range:'Matinee!E5'}}]}));
  assert.throws(()=>replay(selected,{...job,steps:[{tool:'overview',apply:true}]}));
  assert.throws(()=>replay(selected,{...job,steps:Array(17).fill({tool:'overview'})}));
});

test('Offline questions resolve to replayable typed fields, with no chat server',t=>{
  const out=fs.mkdtempSync(resolve(tmpdir(),'kh-summary-'));
  t.after(()=>fs.rmSync(out,{recursive:true,force:true}));
  const recipe=resolve(out,'attendees.khrecipe.json');
  const options=['--tools','summarize','--sheet','Orders'];
  const direct=run(...options,'--recipe-out',recipe,file,'summarize','BoxOffice','Top 2 Section by Seats where Price = 24');
  assert.equal(direct.status,0,direct.stderr);
  const answer=JSON.parse(direct.stdout);
  assert.equal(answer.items[0].value,38);assert.equal(answer.items[0].label,'Circle');
  const job=JSON.parse(fs.readFileSync(recipe));
  assert.deepEqual(job.steps[0].args,{table:'BoxOffice',aggregate:'sum',field:'Seats',by:'Section',
    period:'exact',order:'desc',limit:2,offset:0,where:{field:'Price',equals:24}});
  const result=run(...options,file,'run',recipe);
  assert.equal(result.status,0,result.stderr);
  assert.deepEqual(JSON.parse(result.stdout).steps[0].result.items,answer.items);
  const spanish=run(...options,file,'summarize','Orders!A1:F23','¿Qué Section vendió más Seats?');
  assert.equal(spanish.status,0,spanish.stderr);
  assert.equal(JSON.parse(spanish.stdout).items[0].label,'Circle');
  const bad=run(...options,file,'summarize','BoxOffice','!untrusted request');
  assert.equal(bad.status,1);assert.doesNotMatch(bad.stderr,/untrusted request/);
  assert.equal(run('--tools','overview',file,'summarize','BoxOffice','Gross').status,1);
});

test('Save an exact baseline and distinguish mismatches, denied access and empty checks in CLI runs',t=>{
  const folder=fs.mkdtempSync(resolve(tmpdir(),'kh-cells-'));
  t.after(()=>fs.rmSync(folder,{recursive:true,force:true}));
  const target=resolve(folder,'receipt.json');
  const capture=['--sheet','Orders','--tools','check_cells,read_range','--audit','--recipe-out',target,
    file,'capture_checks','Orders!C3:E3'];
  const saved=run(...capture);
  assert.equal(saved.status,0,saved.stderr);assert.equal(JSON.parse(saved.stdout).captured,3);
  assert.equal(JSON.parse(saved.stderr).tool,'read_range');
  assert.equal(run(...capture).status,1);
  const job=JSON.parse(fs.readFileSync(target));
  assert.deepEqual(job,JSON.parse(fs.readFileSync(resolve(__dirname,'../../examples/Matinee-Check.khrecipe.json'))));
  const base=['--require-pass','--tools','check_cells',file,'run'];
  assert.equal(run(...base,target).status,0);
  job.steps[0].args.checks[0].expected=3;
  fs.writeFileSync(target,JSON.stringify(job));
  const changed=run(...base,target);
  assert.equal(changed.status,2,changed.stderr);
  assert.deepEqual(JSON.parse(changed.stdout).checks,{checked:3,passed:2,failed:1,ok:false});
  assert.equal(run(file,'run',target).status,0);
  assert.equal(run('--require-pass',file,'check_cells',JSON.stringify(job.steps[0].args)).status,2);
  assert.equal(run('--sheet','Matinee',...base,target).status,1);
  assert.equal(run('--require-pass',file,'run',resolve(__dirname,'../../examples/Matinee.khrecipe.json')).status,1);
  assert.equal(run('--require-pass',file,'overview').status,1);
});

test('A formula scan can fail a saved recipe even if the total looks plausible',t=>{
  const dir=fs.mkdtempSync(resolve(tmpdir(),'kh-audit-'));
  t.after(()=>fs.rmSync(dir,{recursive:true,force:true}));
  const target=resolve(dir,'week.khartoum'),recipe=resolve(dir,'week.khrecipe.json');
  const rows=[['2','40','=A1*B1'],['3','20','60'],['4','12','=A3*B3'],['','','=SUM(C1:C3)']];
  const write=()=>fs.writeFileSync(target,JSON.stringify({name:'Week',index:0,sheets:[{name:'Sales',rows,styles:{}}]}));
  write();
  const first=run('--recipe-out',recipe,'--require-pass',target,'audit_formulas','Sales!A1:C3');
  assert.equal(first.status,2,first.stderr);assert.equal(JSON.parse(first.stdout).items[0].kind,'constant');
  assert.doesNotMatch(fs.readFileSync(recipe,'utf8'),/A1\*|A3\*|60/);
  const replay=()=>run('--tools','audit_formulas','--require-pass',target,'run',recipe);
  assert.equal(replay().status,2);
  rows[1][2]='=A2*B2';write();
  const next=replay();assert.equal(next.status,0,next.stderr);
  assert.deepEqual(JSON.parse(next.stdout).checks,{checked:1,passed:1,failed:0,ok:true});
});

test('CLI relationship maps replay with fresh calculations on both formats',t=>{
  const dir=fs.mkdtempSync(resolve(tmpdir(),'kh-links-'));
  t.after(()=>fs.rmSync(dir,{recursive:true,force:true}));
  const job=resolve(dir,'worksheet.khrecipe.json');
  const result=run('--tools','worksheet_links','--recipe-out',job,file,'worksheet_links','Matinee');
  assert.equal(result.status,0,result.stderr);
  const links=JSON.parse(result.stdout);
  assert.equal(links.total,2);assert.equal(links.formulas,41);
  for(const source of [file,file.replace('.xlsx','.khartoum')]){
    const repeated=run('--tools','worksheet_links',source,'run',job);
    assert.equal(repeated.status,0,repeated.stderr);
    assert.deepEqual(JSON.parse(repeated.stdout).steps[0].result,links);
    const limited=run('--sheet','Matinee','--sheet','Daily',source,'run',job);
    assert.equal(JSON.parse(limited.stdout).steps[0].result.total,1);
  }
});

test('Inferred table rules are observations until the operator selects and saves specific checks',t=>{
  const dir=fs.mkdtempSync(resolve(tmpdir(),'kh-rule-'));
  t.after(()=>fs.rmSync(dir,{recursive:true,force:true}));
  const target=resolve(dir,'rules.khrecipe.json'),sheet=resolve(__dirname,'../../examples/Continuity.xlsx');
  const range='Shows!B8:H20';
  const suggestions=run('--tools','suggest_checks',sheet,'suggest_checks',range);
  assert.equal(suggestions.status,0,suggestions.stderr);
  const hints=JSON.parse(suggestions.stdout);
  assert.equal(hints.total,4);
  assert.deepEqual(hints.items.map(i=>i.matched),[10,11,12,12]);
  assert.equal(hints.items[0].first,'Shows!F11');
  assert(!('ok' in hints));assert(!('checked' in hints));
  const operator={range,rules:hints.items.slice(0,2).map(h=>h.condition)};
  const args=['--tools','check_table','--require-pass'];
  const result=run(...args,'--recipe-out',target,sheet,'check_table',JSON.stringify(operator));
  assert.equal(result.status,2,result.stderr);
  const recipe=JSON.parse(fs.readFileSync(target));
  assert.deepEqual(recipe.steps,[{tool:'check_table',args:operator}]);
  assert.doesNotMatch(JSON.stringify(recipe),/first|matched|F11|suggest_checks/);
  const replay=run(...args,sheet.replace('.xlsx','.khartoum'),'run',target);
  assert.equal(replay.status,2,replay.stderr);
  assert.deepEqual(JSON.parse(replay.stdout).checks,{checked:2,passed:0,failed:2,ok:false});
  assert.equal(run('--require-pass',sheet,'suggest_checks',range).status,1);
});
