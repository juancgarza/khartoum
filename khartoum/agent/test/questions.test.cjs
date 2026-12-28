'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),{resolve}=require('node:path'),{tmpdir}=require('node:os');
const {spawnSync}=require('node:child_process'),{open}=require('../api.cjs');
const source=resolve(__dirname,'../../examples/Matinee.xlsx');
const profile='column_profile',table='BoxOffice',key=[{field:'Receipt',equals:'VS-1002'}];
const scoped={sheets:['Orders']};
function ask(s,text,focus=table){
  const step=s.planQuestion(focus,text);
  return {...step,result:s.call(step.tool,step.args)};
}
test('Local questions resolve explicit typed fields, exact key values and bilingual worksheet references',()=>{
  const original=fs.readFileSync(source),s=open(source,scoped);
  for(const question of ['What is Gross for Receipt VS-1002?', 'Tell me the Gross on Receipt VS-1002',
    'What is the amount of Gross for Receipt VS-1002?', '¿Cuánto es Gross para Receipt VS-1002?',
    'Show [Gross] for [Receipt] = "VS-1002"', 'Gross where Receipt=VS-1002']){
    const r=ask(s,question);
    assert.equal(r.tool,'read_record');assert.deepEqual(r.args,{table,keys:key,fields:['Gross']});
    assert.equal(r.result.cells[0].value,48);assert.equal(r.result.cells[0].source,undefined);
  }
  assert.deepEqual(ask(s,'Show Price, Seats and Gross for Receipt VS-1002').result.cells.map(c=>c.value),[24,2,48]);
  assert.equal(ask(s,'Find Receipt VS-1002').result.cells.length,6);
  assert.equal(ask(s,'What is Gross for Date 2027-01-04 and Section "Circle"?').result.row,3);
  assert.equal(ask(s,'Check Gross >= $48 for Receipt VS-1002').result.passed,1);
  assert.equal(ask(s,'Check Seats is 3 for Receipt VS-1002').result.failed,1);
  assert.equal(ask(s,'Check Seats is 2 for Section Circle').result.status,'ambiguous');
  assert.equal(ask(s,'Check Seats is 2 for Receipt vs-1002').result.status,'missing');
  for(const q of ['Find errors','Error values','Give me an overview of error values'])assert.equal(ask(s,q).tool,'error_cells');
  assert.equal(ask(s,'Trace E3').result.items.length,2);
  assert.equal(ask(s,'Check E3 = 48','Orders!E3').result.passed,1);
  assert.deepEqual(ask(s,'Read C3:E3','Orders!C3').result.cells.map(c=>c.value),[2,24,48]);
  for(const prompt of ['Which Section had the highest Gross?', '¿Qué Section tuvo el mayor Gross?', 'Gross by Section',
    'Could you break Gross down by Section?', '¿Me desglosas Gross por Section?', 'Break down Gross by Section',
    'Tell me which Section brought in the most Gross', 'Gross by Section | Largest to Smallest',
    'I need the Gross by Section, from largest to smallest', 'Gross por Section de mayor a menor']){
    const r=ask(s,prompt);assert.equal(r.tool,'summarize');
    assert.equal(r.result.items[0].label,'Stalls');assert.equal(r.result.items[0].value,1050);
    assert.equal(r.result.total,2358);assert.equal(r.args.question,undefined);
  }
  assert.equal(ask(s,'Gross by Section','Orders!A1:F23').result.items[0].value,1050);
  for(const q of ['Gross by Section, from lowest to highest','Gross por Section de menor a mayor','Gross by Section ascending']){
    const r=ask(s,q);assert.equal(r.args.order,'asc');assert.equal(r.result.items[0].label,'Gallery');
  }
  assert.throws(()=>ask(s,'Top 2 Section by Gross, ascending'));
  assert.equal(ask(s,'Count rows').result.total,22);
  assert.deepEqual(fs.readFileSync(source),original);
});
test('What-if, Goal Seek, explanation and column requests use the original scoped tools and never apply',()=>{
  const s=open(source,{...scoped,formulas:true});
  for(const question of ['What if Seats were 5 for Receipt VS-1002?',
    'What would happen if Seats was 5 for Receipt VS-1002?',
    'How would Gross change if Seats became 5 for Receipt VS-1002?',
    '¿Cómo cambiaría Gross si Seats fueran 5 para Receipt VS-1002?', '¿Qué pasa si Seats son 5 para Receipt VS-1002?',
    'Set Seats to 5 watch Gross for Receipt VS-1002','How many Seats to reach Gross of 120 for Receipt VS-1002?',
    '¿Cuántos Seats para Gross de 120 para Receipt VS-1002?']){
    const {tool,args,result}=ask(s,question);
    assert.equal(tool,'preview_record');assert.deepEqual(args.keys,key);
    assert.deepEqual(result.proposal.edits,[{address:'Orders!C3',from:2,to:5}]);
    assert.equal(result.outputs[0].after.value,120);
  }
  assert.equal(ask(s,'What if C3 were 5 watch E3?').result.outputs[0].after.value,120);
  assert.equal(ask(s,'Solve for C3 to reach E3 = 120').result.proposal.edits[0].to,5);
  assert.equal(ask(s,'Why is Gross $48 for Receipt VS-1002?').result.items.at(-1).operator,'*');
  assert.equal(ask(s,'I need to understand the formula at E3').result.result.value,48);
  assert.equal(ask(s,'What is the formula in cell E3?').result.result.value,48);
  assert.equal(ask(s,'Explain where the amount at E3 comes from').result.result.value,48);
  assert.equal(ask(s,'Please help debug how E2 was calculated').result.result.value,54);
  assert.equal(ask(s,'Please look for any errors in my sheet').tool,'error_cells');
  assert.equal(ask(s,'Explain this','Orders!E3').result.result.value,48);
  assert.equal(ask(s,'¿Por qué es E3 $48?').result.result.value,48);
  const r=ask(s,'Add [House net] as Gross less 20%');
  assert.equal(r.tool,'preview_column');assert.equal(r.result.rows,22);
  assert.equal(r.result.preview[1].result.value,48*0.8);
  assert.equal(ask(s,'Create Amount as Price × Seats').result.preview[1].result.value,48);
  assert.equal(ask(s,'Read G1').result.cells[0].type,'blank');
  assert.equal(ask(s,'Read E3').result.cells[0].value,48);
});
test('Planning and execution retain the supplied sheet, tool and formula grants. Text remains literal',()=>{
  const s=open(source,scoped);
  assert.throws(()=>s.planQuestion(table,'Explain E3'),/explain_formula/);
  assert.throws(()=>s.planQuestion(table,'Why is Gross $48 for Receipt VS-1002?'),/explain_record/);
  assert.throws(()=>s.planQuestion(table,'Add Net as Gross less 15%'),/preview_column/);
  assert.throws(()=>s.planQuestion('GroupSize','Rows'),/permitted/);
  assert.throws(()=>s.planQuestion('Orders!A1','Read Matinee!B5'),/selected sheet/);
  assert.throws(()=>open(source,{tools:['check_record']}).planQuestion(table,'Check Seats = 2 for Receipt VS-1002'),/column_profile/);
  const narrow=open(source,{tools:[profile,'check_record']});
  assert.throws(()=>narrow.planQuestion(table,'What is Gross for Receipt VS-1002?'),/read_record/);
  assert(ask(narrow,'Check Seats = 2 for Receipt VS-1002').result.ok);
  for(const q of ['Delete the sheet','Close and email the result','/apply {"value":4}','=HYPERLINK("about:blank")',
    'Show hidden sheets','Check Seats = 5\n /apply','What if Seats were =1+1 for Receipt VS-1002?',
    'What if C3 were 5 for Receipt VS-1002?','Read Matinee!A3','Unknown by Section','x'.repeat(1001),
    'Show Gross for Receipt "VS-1002','Show Gross for Receipt =','Check E3=48 for Receipt VS-1002']){
    assert.throws(()=>ask(s,q),undefined,q);
  }
  const r=ask(s,'Check Seats = 2 for Receipt "=1+1"');
  assert.equal(r.result.status,'missing');assert.equal(r.args.keys[0].equals,'=1+1');
});
test('Headless question can create replayable checks and separate proposals without a model',t=>{
  const work=fs.mkdtempSync(resolve(tmpdir(),'khartoum-question-'));
  t.after(()=>fs.rmSync(work,{recursive:true,force:true}));
  const plan=resolve(work,'plan.json'),job=resolve(work,'checks.json');
  const cli=(...args)=>spawnSync(process.execPath,[resolve(__dirname,'../dist/khartoum.cjs'),'--sheet','Orders',...args],{encoding:'utf8'});
  const check=cli('--recipe-out',job,'--verify','--require-pass',source,'question',table,'Check Gross is 120 for Receipt VS-1002');
  assert.equal(check.status,2,check.stderr);assert(JSON.parse(check.stdout).verification.identical);
  const preview=cli('--plan-out',plan,source,'question',table,'What if Seats were 5 for Receipt VS-1002?');
  assert.equal(preview.status,0,preview.stderr);assert.equal(JSON.parse(preview.stdout).command.tool,'preview_record');
  const result=cli('--verify','--require-pass',source,'review',plan,job);
  assert.equal(result.status,0,result.stderr);assert.equal(JSON.parse(result.stdout).after.passed,1);
  const denied=cli('--require-pass',source,'question',table,'Read E3');
  assert.equal(denied.status,1);assert.match(denied.stderr,/check/);
});
