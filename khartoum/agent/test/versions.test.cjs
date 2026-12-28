'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),{resolve}=require('node:path'),{tmpdir}=require('node:os');
const {spawnSync}=require('node:child_process');
const {open}=require('../api.cjs'),create=require('../dist/workbook.cjs');
const xlsx=resolve(__dirname,'../../examples/Matinee.xlsx'),native=resolve(__dirname,'../../examples/Matinee.khartoum');
const cli=resolve(__dirname,'../dist/khartoum.cjs'),tool='compare_records';
const keys=['Receipt'],fields=['Seats','Gross'],spec={table:'BoxOffice',keys,fields};
const args={before:spec,after:spec,attached:true};
const job={format:'khartoum.recipe/v1',steps:[{tool,args}]};
const grant={sheets:['Orders'],tools:[tool]};
function sheet(name,rows,extra={}){
  return {name,rows,styles:{},tables:[{name,columns:rows[0].map(name=>({name})),header:true,totals:false,
    range:[0,0,rows[0].length-1,rows.length-1]}],...extra};
}
const book=sheets=>Buffer.from(JSON.stringify({name:'Revisions',index:0,sheets}));
const a=[['Receipt','Seats','Gross'],['01','2','=B2*3'],['private-key','4','=B3*3'],['💡','7','=B4*3']];
const b=[a[0],['💡','7','=B2*3'],['01','2','6'],['private-key','5','=B4*3']];
function compare(options={},permissions={formulas:true},left=a,right=b){
  const r=create().openWorkbook(book([sheet('Earlier',left),sheet('Latest',right)]),'khartoum','Pair',permissions,46383.25);
  return r.call(tool,{before:{...spec,table:'Earlier'},after:{...spec,table:'Latest'},...options});
}
test('Sorted records, changed inputs and relative formulas are counted separately',()=>{
  const values=compare();
  assert.equal(values.moved,3);assert.equal(values.passed,2);assert.equal(values.cells,2);
  assert.equal(values.formulaChanges,0);assert.deepEqual(values.items[0].values,[1,2]);
  const all=compare({formulas:true,status:'all'});
  assert.deepEqual(all.counts,{same:1,changed:2,added:0,removed:0,duplicate:0,invalid_key:0});
  assert.deepEqual(all.items.map(r=>[r.before.first,r.after.first,r.status]),[
    ['Earlier!A2','Latest!A3','changed'],['Earlier!A3','Latest!A4','changed'],['Earlier!A4','Latest!A2','same']]);
  assert.equal(all.valueChanges,2);assert.equal(all.formulaChanges,1);assert.equal(all.cells,3);
  assert.deepEqual(all.items[0].formulas,[2]);assert.deepEqual(all.items[2].formulas,[]);
  assert.doesNotMatch(JSON.stringify(all),/private-key|💡|=B|RC\[/);
  const page=compare({formulas:true,status:'moved',limit:1,offset:1});
  assert.deepEqual(page.items,[all.items[1]]);assert.equal(page.next,2);assert.equal(page.failed,2);
  const range=compare({before:{range:'Earlier!A1:C4',keys,fields},after:{range:'Latest!A1:C4',keys,fields}});
  assert.deepEqual(range.counts,values.counts);
  assert.throws(()=>compare({formulas:true},{}),/formula access/);
  assert.throws(()=>compare({before:{...spec,table:'Earlier',fields:['Receipt','Gross']}}),/only once/);
  assert.throws(()=>compare({before:{...spec,table:'Earlier',fields:['Gross']}}),/number of/);
  assert.throws(()=>compare({filename:xlsx}),/Invalid arguments/);
  assert.throws(()=>compare({attached:true}),/reference workbook/);
  assert.throws(()=>compare({}, {sheets:['Latest']}),/permitted/);
});
test('Duplicate and missing rows never match. Numeric tolerance preserves type and exact identity',()=>{
  const first=[a[0],['A','1','3'],['B','3','9'],['C','1','3'],['D','2','6']];
  const next=[a[0],['B','3','9'],['B','3','9'],['','1','3'],['C','1','3.01'],['D','2',"'6"],['E','9','27']];
  const res=compare({tolerance:0.1},{},first,next);
  assert.deepEqual(res.counts,{same:1,changed:1,added:1,removed:1,duplicate:1,invalid_key:1});
  assert.equal(res.items[0].side,'before');assert.equal(res.items[1].after.count,2);
  assert.deepEqual(res.items[2].values,[2]);assert.equal(res.items[3].invalidKey,1);
  assert.equal(compare({tolerance:0},{},first,next).counts.changed,2);
});
test('The reference has its own visibility, protection, permission and input checks',()=>{
  const bytes=book([sheet('BoxOffice',a)]);
  const openPair=options=>create().openWorkbook(bytes,'khartoum','Pair',{tools:[tool]},46383.25,
    {source:book([sheet('BoxOffice',a,options)]),kind:'khartoum',name:'Base'});
  for(const opts of [{hiddenRows:[1]},{hiddenCols:[0]},{styles:{B2:{hideFormula:true}},protection:{sheet:true}}]){
    const r=openPair(opts);
    assert.throws(()=>r.call(tool,args),/heading|restricted|hidden|visible|accessible/);
    assert.throws(()=>r.call('read_range',{range:'BoxOffice!A1'}),/unavailable/);
  }
  assert.throws(()=>open(xlsx,{tools:['read_record']},{against:xlsx}),/compare_records/);
});
function setup(t){
  const dir=fs.mkdtempSync(resolve(tmpdir(),'Khartoum pair '));
  t.after(()=>fs.rmSync(dir,{recursive:true,force:true}));
  const file=name=>resolve(dir,name);
  const edited=JSON.parse(fs.readFileSync(native));
  const rows=edited.sheets[1].rows;
  rows[2][2]='5';rows.splice(1,rows.length-1,...rows.slice(1).reverse());
  fs.writeFileSync(file('edit.khartoum'),JSON.stringify(edited));
  return file;
}
test('Frozen reference bytes survive file replacement and gate an independent proposal after sorting',t=>{
  const file=setup(t),saved=file('original.xlsx'),next=file('edit.khartoum');
  fs.copyFileSync(xlsx,saved);
  const s=open(next,{...grant,tools:[tool,'preview_record']},{against:saved});
  fs.writeFileSync(saved,'not a workbook');
  const result=s.call(tool,args);
  assert.equal(result.moved,22);assert.equal(result.passed,21);assert.equal(result.checked,22);
  assert.equal(result.items[0].address,'Orders!F22');
  const change={table:'BoxOffice',keys:[{field:'Receipt',equals:'VS-1002'}],input:'Seats',value:2,watch:['Gross']};
  const plan=s.call('preview_record',change).proposal;
  assert.equal(plan.edits[0].address,'Orders!C22');
  const review=s.review(plan,job,{verify:true,details:true});
  assert.equal(review.before.passed,21);assert.equal(review.after.passed,22);assert(review.verification.identical);
  assert.equal(review.steps[0].before.cells,2);assert.equal(review.steps[0].after.cells,0);
  assert(s.verify(job).identical);assert.deepEqual(s.call(tool,args),result);
});
test('Compare tool, saved recipe and isolated batch workers take a baseline from the operator only',t=>{
  const file=setup(t),recipe=file('versions.khrecipe.json'),next=file('edit.khartoum');
  const flags=['--tools',tool,'--sheet','Orders','--require-pass','--verify','--against',xlsx];
  function run(code,...argv){
    const p=spawnSync(process.execPath,[cli,...argv],{encoding:'utf8',timeout:45000});
    assert.equal(p.status,code,p.stderr);return JSON.parse(code===1?p.stderr:p.stdout);
  }
  const result=run(2,...flags,'--recipe-out',recipe,next,tool,JSON.stringify({before:spec,after:spec}));
  assert.equal(result.failed,1);assert.equal(result.verification.identical,true);
  assert.deepEqual(JSON.parse(fs.readFileSync(recipe)),job);
  const same=run(0,...flags,native,'run',recipe);
  assert(same.checks.ok);assert.equal(same.checks.passed,22);
  const batch=run(2,...flags,'batch',recipe,native,next);
  assert.equal(batch.totals.verified,2);assert.equal(batch.totals.checked,44);assert.equal(batch.totals.failed,1);
  assert.doesNotMatch(JSON.stringify(batch),/BoxOffice|Orders|VS-1002|Matinee|F22/);
  assert.match(run(1,next,'run',recipe).error,/reference/);
  assert.match(run(1,'batch',recipe,next).error,/against/);
  assert.match(run(1,'--against',xlsx,next,'read_range','Orders!F3').error,/against/);
});
