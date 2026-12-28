'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),{resolve}=require('node:path'),{tmpdir}=require('node:os');
const {spawnSync}=require('node:child_process'),{open}=require('../api.cjs');
const create=require('../dist/workbook.cjs'),batch=require('../../web/agent-batch.js');
const source=resolve(__dirname,'../../examples/Matinee.xlsx');
const reference=require('../../examples/Matinee-Record.khplan.json');
const job=require('../../examples/Matinee-Record.khrecipe.json');
const {table,keys}=reference.request,read={table,keys,fields:['Seats','Gross']};
const request=job.steps[0].args;
const grant={tools:['read_record','check_record','preview_record'],sheets:['Orders']};
function fixture(rows,options={},permissions=grant,book={}){
  const sheet={name:'Orders',rows,styles:{},tables:[{name:table,columns:rows[0].map(name=>({name})),
    header:true,totals:false,range:[0,0,rows[0].length-1,rows.length-1]}],...options};
  const bytes=Buffer.from(JSON.stringify({name:'Matinee',index:0,sheets:[sheet],...book}));
  return create().openWorkbook(bytes,'khartoum','Matinee',permissions,46383.25);
}
const rows=[['Receipt','Seats','Gross'],['VS-1001','2','=B2*24'],['VS-1002','2','=B3*24']];
const scenario={table,keys,input:'Seats',value:5,watch:['Gross']};
const rule={table,keys,checks:[{field:'Gross',expected:120}]};
const checks={format:job.format,steps:[{tool:'check_record',args:rule}]};
test('Record read, check and Goal Seek resolve the same receipt and replay without touching the book',()=>{
  const original=fs.readFileSync(source);
  const s=open(source,grant),sale=s.call('read_record',read);
  assert.equal(sale.status,'unique');assert.equal(sale.row,3);
  assert.deepEqual(sale.cells.map(c=>c.value),[2,48]);
  assert(!sale.cells[1].source);assert(sale.cells[1].formula);
  assert(open(source,{...grant,formulas:true}).call('read_record',read).cells[1].source);
  const why={table,keys,field:'Gross'};
  assert.throws(()=>open(source,{tools:['explain_record']}),/formula access/);
  assert.throws(()=>s.call('explain_record',why),/unavailable/);
  const only=open(source,{...grant,formulas:true,tools:['explain_record']});
  const explanation=only.call('explain_record',why);
  assert.equal(explanation.record.row,3);assert.equal(explanation.address,'Orders!E3');
  assert.equal(explanation.result.value,48);assert.equal(explanation.items.at(-1).operator,'*');
  assert(only.verify({format:job.format,steps:[{tool:'explain_record',args:why}]}).identical);
  assert.equal(s.call('check_record',request).passed,2);
  const preview=s.call('preview_record',reference.request);
  assert.equal(preview.outputs[0].after.value,120);
  assert.deepEqual(preview.proposal,reference);
  const tested=s.review(preview.proposal,job,{verify:true});
  assert(tested.verification.identical);assert(tested.after.ok);assert.equal(tested.before.passed,2);
  assert.deepEqual(tested.steps[0].fixed,[2,4]);
  assert.doesNotMatch(JSON.stringify(tested),/1002|Seats|Orders|Gross|120|48|BoxOffice/);
  assert.deepEqual(s.call('read_record',read),sale);
  assert.deepEqual(fs.readFileSync(source),original);
  assert.throws(()=>open(source,{tools:['preview_inputs','check_record']}).review(reference,job),/preview_record/);
  assert.throws(()=>open(source,{tools:['preview_record']}).review(reference,job),/unavailable/);
  assert.throws(()=>open(source,{sheets:['Matinee']}).call('read_record',read),/permitted/);
  assert.throws(()=>s.recipes.validate({format:job.format,steps:[{tool:'preview_record',args:scenario}]}),/unavailable/);
});
test('Recipes follow the key after sorting, inserting or moving columns. Existing proposals pin the original record and coordinates',()=>{
  const s=fixture(rows),plan=s.call('preview_record',scenario).proposal;
  const sorted=fixture([rows[0],['VS-1002','2','=B2*24'],['VS-1001','2','=B3*24']]);
  assert.deepEqual(s.call('check_record',rule).items.map(c=>c.address),['Orders!C3']);
  assert.deepEqual(sorted.call('check_record',rule).items.map(c=>c.address),['Orders!C2']);
  assert.deepEqual(sorted.call('preview_record',scenario).proposal.edits,[{address:'Orders!B2',from:2,to:5}]);
  assert.throws(()=>sorted.checkPlan(plan,checks),/moved/);
  const moved=fixture([['Gross','Receipt','Seats'],['0','NEW','0'],['=C3*24','VS-1001','2'],['=C4*24','VS-1002','5']]);
  const checked=batch.replay(moved,checks);
  assert(checked.checks.ok);assert.equal(checked.steps[0].result.items[0].address,'Orders!A4');
  assert.equal(moved.call('preview_record',scenario).proposal,null);
  assert.throws(()=>moved.checkPlan(plan,checks));
  for(const mutate of [p=>p.apply=true,p=>p.record.row=2,p=>p.request.keys[0].equals='VS-1001',
    p=>p.edits[0].address='Orders!B2',p=>p.watch=[],p=>p.request.value=4,p=>p.request.formula='=42']){
    const fake=structuredClone(plan);mutate(fake);
    assert.throws(()=>s.checkPlan(fake,checks),undefined,mutate.toString());
  }
  assert.equal(s.call('read_record',read).cells[0].value,2);
});
test('Absence and ambiguity fail every assertion without selecting the first match or exposing values',()=>{
  for(const status of ['missing','ambiguous']){
    const data=status==='missing'?rows.slice(0,2):[...rows,['VS-1002','3','=B4*24']];
    const s=fixture(data);
    assert.throws(()=>s.call('read_record',read),/matches/);
    assert.throws(()=>s.call('preview_record',scenario),/matches/);
    const r=s.call('check_record',rule);
    assert.equal(r.status,status);assert.equal(r.failed,1);assert.equal(r.items[0].address,null);
    assert.equal(r.items[0].actual,undefined);
    const batchResult=batch.run(()=>fixture(data),checks,{index:0,verify:true,locations:true});
    assert.equal(batchResult.status,'review');assert(batchResult.verification.identical);
    assert.deepEqual(batchResult.steps[0].issues,[]);
    assert.doesNotMatch(JSON.stringify(batchResult),/1002|Seats|Orders|Gross|120|BoxOffice/);
    if(status==='ambiguous'){
      const key=[...keys,{field:'Seats',equals:3}];
      assert.equal(s.call('read_record',{...read,keys:key}).row,4);
    }
  }
});
test('Exact typed keys preserve leading zeroes, booleans, raw numbers, text dates, calendar systems and literal formulas',()=>{
  const ids=["'001","'1",'1','TRUE','false',"'=NOW()", 'VS-1002','vs-1002',"'2027-01-04",'46391'];
  const s=fixture([rows[0],...ids.map((value,j)=>[value,String(j),''])],{styles:{A11:{format:'date'}}});
  const by=(session,equals)=>session.call('read_record',{...read,keys:[{field:'Receipt',equals}]}).row;
  for(const [j,key] of ['001','1',1,true,false,'=NOW()','VS-1002','vs-1002','2027-01-04',{date:'2027-01-04'}].entries()){
    assert.equal(by(s,key),j+2,JSON.stringify(key));
  }
  assert.throws(()=>by(s,46391),/No record/);
  assert.throws(()=>by(s,{date:'2027-02-29'}),/date/);
  const epoch=fixture([rows[0],['44929','2','48']],{styles:{A2:{format:'date'}}},grant,{date1904:true});
  assert.equal(by(epoch,{date:'2027-01-04'}),2);
});
test('Hidden keys, hidden rows, invalid shapes, mismatched inputs and unstable calculated keys block actions',()=>{
  for(const options of [{hiddenRows:[1]},{hiddenRows:[0]},{hiddenCols:[0]},{hiddenCols:[2]}]){
    const s=fixture(rows,options);
    assert.throws(()=>s.call('read_record',read));assert.throws(()=>s.call('preview_record',scenario));
  }
  const s=fixture(rows);
  for(const changes of [{keys:[]},{keys:[...keys,{field:'RECEIPT',equals:'x'}]},
    {keys:[{field:'Receipt',equals:'  '}]},{keys:[{field:'Receipt',equals:null}]},{fields:['Gross','gross']},
    {fields:['Missing']},{range:'Orders!A1:C3'},{visibleOnly:true}]){
    assert.throws(()=>s.call('read_record',{...read,...changes}));
  }
  for(const changes of [{value:'=42'},{value:true},{output:'Gross'},{goal:60},{watch:[]},{input:'receipt'},
    {watch:['Gross','gross']},{input:'Gross'},{keys:[{field:'Gross',equals:48},...keys]}]){
    assert.throws(()=>s.call('preview_record',{...scenario,...changes}));
  }
  const other=fixture([rows[0],['=B3','2','=B2*24'],['5','2','=B3*24']]);
  assert.throws(()=>other.call('preview_record',{...scenario,keys:[{field:'Receipt',equals:5}]}),/stable key/);
  assert.throws(()=>s.call('check_record',{...rule,checks:[{field:'Gross',expected:'48',tolerance:1}]}));
});
test('CLI saves a record plan and a portable check. Require-pass stops on review and accepts the verified copy',t=>{
  const dir=fs.mkdtempSync(resolve(tmpdir(),'kh-record-')),plan=resolve(dir,'plan'),recipe=resolve(dir,'recipe');
  t.after(()=>fs.rmSync(dir,{recursive:true,force:true}));
  const run=(...args)=>spawnSync(process.execPath,[resolve(__dirname,'../dist/khartoum.cjs'),'--tools',grant.tools.join(','),...args],{encoding:'utf8'});
  const a=run('--recipe-out',recipe,'--verify','--require-pass',source,'check_record',JSON.stringify(request));
  assert.equal(a.status,2,a.stderr);assert(JSON.parse(a.stdout).verification.identical);
  const b=run('--plan-out',plan,source,'preview_record',JSON.stringify(reference.request));
  assert.equal(b.status,0,b.stderr);
  const c=run('--require-pass','--verify',source,'review',plan,recipe);
  assert.equal(c.status,0,c.stderr);assert(JSON.parse(c.stdout).after.ok);
  const d=run('--require-pass','--verify',source,'run',recipe);
  assert.equal(d.status,2,d.stderr);
});
