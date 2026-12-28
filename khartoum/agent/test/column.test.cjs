'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),{resolve}=require('node:path'),{tmpdir}=require('node:os');
const {spawnSync}=require('node:child_process'),{open}=require('../api.cjs');
const create=require('../dist/workbook.cjs');
const source=resolve(__dirname,'../../examples/Matinee.xlsx');
const reference=require('../../examples/Matinee-Net.khplan.json');
const rules=require('../../examples/Matinee-Net.khrecipe.json');
const grant={formulas:true},request={...reference.request,watch:reference.watch.map(e=>e.address)};
const recipe=(...checks)=>({format:rules.format,steps:[{tool:'check_cells',args:{checks}}]});
const read=(s,range)=>s.call('read_range',{range}).cells;
const preview=(s,args)=>s.call('preview_column',args);
const base={table:'Trades',name:'Value',operation:'product',left:'Units',right:'Cost'};
function sheet(){
  return {name:'Desk',styles:{},rows:[['Units','Cost'],['2','45'],['4','6']],
    tables:[{name:'Trades',columns:[{name:'Units'},{name:'Cost'}],header:true,totals:false,range:[0,0,1,2]}]};
}
function fixture(s=sheet(),permissions=grant,other=[]){
  const bytes=Buffer.from(JSON.stringify({name:'Test',index:0,sheets:[s,...other]}));
  return create().openWorkbook(bytes,'khartoum','Test',permissions,46383.25);
}
test('Calculated columns are scoped proposals. Checks see the projected shape and the original stays untouched',()=>{
  const original=fs.readFileSync(source);
  const s=open(source,grant),plain=open(source),before=read(s,'Orders!G1:G4');
  assert.throws(()=>preview(plain,request),/unavailable/);
  assert.throws(()=>open(source,{tools:['preview_column']}),/formula access/);
  assert.throws(()=>preview(open(source,{...grant,sheets:['Orders']}),request),/visible worksheet/);
  assert.throws(()=>preview(open(source,{...grant,sheets:['Matinee']}),reference.request),/visible table/);
  const r=preview(s,request);
  assert.deepEqual(r.proposal,reference);assert.equal(r.changed,23);assert.equal(r.rows,22);
  assert.equal(r.preview[1].result.display,'$38.40');
  assert.deepEqual(r.outputs.map(v=>v.after.value),[38.4,2358]);
  assert.equal(s.tools().find(t=>t.name==='preview_column').inputSchema.additionalProperties,false);
  assert.throws(()=>s.recipes.validate({format:rules.format,steps:[{tool:'preview_column',args:request}]}),/unavailable/);
  assert.throws(()=>plain.review(reference,rules),/Grant preview_column/);
  assert.throws(()=>open(source,{...grant,tools:['preview_column','check_table']}).review(reference,rules),/unavailable/);
  const report=s.review(reference,rules,{verify:true,details:true});
  assert.equal(report.kind,'column');assert.equal(report.edits,23);
  assert(report.verification.identical);assert.equal(report.before.passed,2);assert.equal(report.after.passed,6);
  assert.equal(report.steps[0].before.missing,2);assert.deepEqual(report.steps[0].fixed,[2,3]);
  assert.equal(report.steps[2].after.status,'passed');
  const short=s.review(reference,rules);
  assert.doesNotMatch(JSON.stringify(short),/House net|Gross|BoxOffice|Orders|38\.4|ROUND/i);
  assert.deepEqual(read(s,'Orders!G1:G4'),before);assert.deepEqual(fs.readFileSync(source),original);
});
test('File plans are regenerated. A balanced source edit, forged expression or injected property invalidates the preview',()=>{
  const s=fixture(),r=preview(s,base),job=recipe({address:'Desk!C2',expected:90});
  const reviewed=s.checkPlan(r.proposal,job);
  assert(reviewed.after.checks.ok);assert(!reviewed.before.checks.ok);
  const changed=sheet();changed.rows[1]=['45','2'];
  assert.throws(()=>fixture(changed).checkPlan(r.proposal,job),/no longer/);
  for(const edit of [
    p=>p.request.name='=1+1',p=>p.formula='=SUM(Trades[Units])',p=>p.request.operation='1+1',
    p=>p.request.value=1,p=>p.request.formula='=NOW()',p=>p.request.left='Missing',
    p=>p.request.watch=[],p=>p.watch=[{address:'Desk!A1'}],p=>p.destination='Desk!D1:D3',
    p=>p.rows=3,p=>p.subtotal='=SUM(A1:A2)',p=>p.sourceStamp='0',p=>p.resultStamp='0',
    p=>p.sheet='Other',p=>p.apply=true,p=>p.display='percent',p=>p.request.right='Cost]]+1'
  ]){
    const plan=structuredClone(r.proposal);edit(plan);
    assert.throws(()=>s.checkPlan(plan,job),undefined,edit.toString());
    assert.equal(read(s,'Desk!C2')[0].value,null);
  }
  assert.deepEqual(preview(s,base),r);
});
test('Adding a column recalculates structured dependencies and projected rules on a private copy',()=>{
  const t=sheet();t.rows[0][4]='=COLUMNS(Trades)';t.rows[1][4]='=SUM(Trades)';
  const s=fixture(t),args={...base,watch:['Desk!E1','Desk!E2','Desk!C3']},r=preview(s,args);
  assert.deepEqual(r.outputs.map(o=>[o.before.value,o.after.value]),[[2,3],[57,171],[null,24]]);
  assert.equal(r.changed,5);assert.equal(read(s,'Desk!E2')[0].value,57);
  const rule=rules=>({tool:'check_table',args:{table:'Trades',rules}});
  const job={format:rules.format,steps:[rule([{field:'Value',rule:'product',left:'Units',right:'Cost'},
    {field:'Units',rule:'minimum',value:3},{field:'Value',rule:'formula'}]),rule([{field:'Value',rule:'no_error'}])]};
  const {before,after}=s.checkPlan(r.proposal,job);
  assert.equal(before.steps[0].result.missing,2);
  assert.equal(before.steps[0].result.items[0].rule,2);assert.equal(before.steps[1].result.missing,1);
  assert.equal(before.checks.failed,4);assert.equal(after.checks.failed,1);
  assert.equal(after.steps[0].result.items[0].rule,2);
  assert.equal(read(s,'Desk!C3')[0].type,'blank');
});
test('Operations preserve argument order, number types, signed rates, errors, dates and structured escaping',()=>{
  const s=fixture();
  for(const [operation,result] of [['sum',47],['difference',-43],['product',90],['ratio',2/45],['margin',-21.5],['percent_change',-43/45]]){
    const r=preview(s,{...base,operation});
    assert(Math.abs(r.preview[0].result.value-result)<1e-12,operation);
  }
  const {right,...input}=base;
  const r=preview(s,{...input,operation:'increase_by',value:-0.125,digits:2});
  assert.equal(r.preview[0].result.value,1.75);assert.equal(r.formula,'=ROUND([@Units]*(1+(-0.125)),2)');
  const zero=preview(s,{...input,operation:'ratio',value:0});
  assert.equal(zero.errors,2);assert.equal(zero.firstError,'Desk!C2');assert.equal(zero.newErrors,2);
  const t=sheet();
  for(const address of ['A2','A3','B2','B3'])t.styles[address]={format:'date'};
  const dates=fixture(t);
  assert.equal(preview(dates,{...base,operation:'days_between'}).preview[0].result.value,-43);
  assert.throws(()=>preview(dates,base),/numeric/);
  const u=sheet();u.rows[1][0]='';u.rows[0][1]=u.tables[0].columns[1].name="Cost]]+100+[@[O'Brien";
  const escaped=preview(fixture(u),{...base,right:u.rows[0][1]});
  assert.equal(escaped.blanks,1);assert.deepEqual(escaped.preview.map(v=>v.result.value),[0,24]);
});
test('Occupied or restricted targets, hidden or nonnumeric inputs and unsupported operations fail closed',()=>{
  for(const edit of [
    t=>t.rows[2][2]='keep',t=>t.rows[0][2]='header',t=>t.rows[1][2]='=""',
    t=>t.rows[2][1]='text',t=>t.rows[1][0]='TRUE',t=>t.rows[2][1]='=NA()',
    t=>t.hiddenRows=[1],t=>t.hiddenCols=[1],t=>t.hiddenCols=[2],
    t=>t.protection={sheet:true},t=>t.tables[0].header=false,t=>t.tables[0].queryName='Import',
    t=>t.styles.C3={checkbox:true},t=>t.notes={C3:'Note'},t=>t.merges=[[2,2,3,2]],
    t=>t.validations=[{range:[2,1,2,2],kind:'whole',op:'between',first:'1',second:'10',allowBlank:true}],
    t=>{t.rows[0][3]='=SEQUENCE(3,2)';t.rows[3]=['','','=SEQUENCE(2)'];t.rows[0][2]='=SEQUENCE(2)'}
  ]){
    const t=sheet();edit(t);
    assert.throws(()=>preview(fixture(t),base),undefined,edit.toString());
  }
  const s=fixture();
  for(const bad of [{name:'units'},{name:'-25'},{name:'=Hidden!A1'},{name:'@Source'},{name:' '},
    {name:'Spoof\u202e'},{digits:-1},{digits:13},{value:1},{formula:'=1'},{total:'sum'},
    {operation:'days_between'},{right:'Missing'},{format:'date'},{left:'Units]+1'},{table:'Other'},{watch:['Desk!B2','Desk!B2']}])
    assert.throws(()=>preview(s,{...base,...bad}),undefined,JSON.stringify(bad));
});
test('CLI can save a new plan, verify it and return a nonzero code when a proposed result fails',t=>{
  const dir=fs.mkdtempSync(resolve(tmpdir(),'kh-column-'));t.after(()=>fs.rmSync(dir,{recursive:true,force:true}));
  const plan=resolve(dir,'net.khplan.json'),job=resolve(dir,'net.khrecipe.json');
  const run=(...args)=>spawnSync(process.execPath,[resolve(__dirname,'../dist/khartoum.cjs'),'--formulas',...args],
    {encoding:'utf8',timeout:30000});
  const out=run('--plan-out',plan,source,'preview_column',JSON.stringify(request));
  assert.equal(out.status,0,out.stderr);assert.deepEqual(JSON.parse(fs.readFileSync(plan)),reference);
  fs.writeFileSync(job,JSON.stringify(rules));
  const checked=run('--verify','--require-pass',source,'review',plan,job);
  assert.equal(checked.status,0,checked.stderr);assert(JSON.parse(checked.stdout).verification.identical);
  fs.writeFileSync(job,JSON.stringify(recipe({address:'Orders!G3',expected:900})));
  assert.equal(run('--require-pass',source,'review',plan,job).status,2);
});
