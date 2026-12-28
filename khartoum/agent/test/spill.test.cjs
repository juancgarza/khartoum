'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const {resolve}=require('node:path'),fs=require('node:fs'),{tmpdir}=require('node:os');
const {spawnSync}=require('node:child_process');
const create=require('../dist/workbook.cjs');
const tool='inspect_spill',grant={formulas:true,tools:[tool]};
const sample=(props={})=>({name:'Sales',rows:[
  ['=SEQUENCE(6,3,12345)','','','','=C1#'],['','internal note'],['','','=""'],[],[],[]],
  merges:[[1,4,3,4]],styles:{},...props});
const workbook=sheet=>Buffer.from(JSON.stringify({name:'Show',index:0,sheets:[sheet,{name:'Other',rows:[['=SEQUENCE(2)']],styles:{}}]}));
const open=(sheet=sample(),access=grant)=>create().openWorkbook(workbook(sheet),'khartoum','Show',access,46383.25);
const inspect=(sheet,addr='Sales!A1',args={})=>open(sheet).call(tool,{address:addr,...args});
test('A spill names occupied cells, blank-looking formulas and empty merged ranges without exposing content',()=>{
  const s=open(),address='Sales!A1',r=s.call(tool,{address});
  assert.deepEqual([r.state,r.origin,r.range,r.columns,r.rows,r.cells,r.occupied,r.structures],['blocked',address,'Sales!A1:C6',3,6,18,2,1]);
  assert.deepEqual(r.items,[
    {kind:'value',address:'Sales!B2',range:'Sales!B2'},
    {kind:'formula',address:'Sales!C3',range:'Sales!C3'},
    {kind:'merge',address:'Sales!B5',range:'Sales!B5:D5'}]);
  assert.doesNotMatch(JSON.stringify(r),/internal|12345|SEQUENCE|Other|=""/);
  const first=s.call(tool,{address,limit:1});
  assert.equal(first.next,1);assert.equal(first.total,3);
  const last=s.call(tool,{address,offset:1});
  assert.equal(last.next,null);assert.deepEqual(last.items,r.items.slice(1));
  last.items[0].kind='forged';
  assert.deepEqual(s.call(tool,{address}),r);
  for(const args of [{address,includeValues:true},{address,limit:40},{address,clear:true},{address,move:'Other!A4'}]){
    assert.throws(()=>s.call(tool,args),/Invalid arguments/);
  }
});
test('The same formula can spill when freed. A child resolves to its origin and fixed arrays stay distinct',()=>{
  const rows=[['=SEQUENCE(6,3,12345)']];
  const s=open(sample({rows,merges:[]}));
  const spill=s.call(tool,{address:'Sales!C6'});
  assert.equal(spill.state,'spilling');assert.equal(spill.total,0);
  assert.deepEqual(s.call(tool,{address:'Sales!A1'}),spill);
  const fixed=inspect(sample({rows,merges:[],arrayTargets:{A1:[3,6]}}),'Sales!B3');
  assert.equal(fixed.state,'fixed');assert.equal(fixed.origin,'Sales!A1');
  const props={rows:[['','=SEQUENCE(4)'],['=SEQUENCE(2,2)']],merges:[]};
  const other=inspect(sample(props),'Sales!A2');
  assert.equal(other.state,'blocked');assert.deepEqual(other.items,[{kind:'dynamic',address:'Sales!B1',range:'Sales!B1:B4'}]);
  assert.throws(()=>s.call(tool,{address:'Sales!E2'}),/spill/);
});
test('A formula grant is required. Scope, visibility and protection cover whole rectangles and structural origins',()=>{
  assert.throws(()=>open(sample(),{tools:[tool]}),/formula access/);
  const s=open(sample(),{...grant,sheets:['Sales']});
  assert.throws(()=>s.call(tool,{address:'Other!A1'}),/visible/);
  assert.throws(()=>s.call(tool,{address:'Sales!C3'}),/spill/);
  for(const opts of [{hiddenRows:[1]},{hiddenCols:[3]},{hiddenCols:[0]},
    {protection:{sheet:true},styles:{C3:{hideFormula:true}}}]){
    assert.throws(()=>inspect(sample(opts)),e=>/visible|unavailable/.test(e.message)&&!/12345|internal|B2|C3/.test(e.message));
  }
  assert.throws(()=>inspect(sample({hiddenCols:[1],merges:[],rows:[['=SEQUENCE(2,3)']]}),'Sales!C2'),/unavailable/);
});
test('Past-edge and oversized requests never look like occupied cells, and a propagated spill has no extent',()=>{
  const large=inspect(sample({rows:[['=SEQUENCE(1000,1001)']]}));
  assert.equal(large.state,'capacity');assert.equal(large.cells,1001000);assert.equal(large.total,0);
  const edge=inspect(sample({rows:[[],['=SEQUENCE(1048576)']]}),'Sales!A2');
  assert.equal(edge.state,'edge');assert.equal(edge.rows,1048576);assert(!('range' in edge));
  const other=inspect(sample({rows:[['=SEQUENCE(3)','', '=A1#'],['x']]}),'Sales!C1');
  assert.equal(other.state,'unknown');assert(!('range' in other));
});
test('English and Spanish plans remain local to the selection and can be saved and verified',t=>{
  const s=open(),address='Sales!A1';
  for(const query of ['Inspect spill','Why won’t A1 spill?',"Why doesn't A1 spill?",'What’s blocking A1?','What is blocking A1?',
    'What is blocking the spill at A1?', '¿Qué bloquea A1?', '¿Qué impide el desbordamiento de A1?']){
    assert.deepEqual(s.planQuestion(address,query),{tool,args:{address}},query);
  }
  assert.throws(()=>s.planQuestion(address,'Inspect spill Other!A1'),/selected sheet/);
  const dir=fs.mkdtempSync(resolve(tmpdir(),'kh-spill-'));
  t.after(()=>fs.rmSync(dir,{recursive:true,force:true}));
  const input=resolve(dir,'private.khartoum'),recipe=resolve(dir,'recipe.json');
  const bytes=workbook(sample());fs.writeFileSync(input,bytes);
  const cli=(...args)=>{
    const r=spawnSync(process.execPath,[resolve(__dirname,'../dist/khartoum.cjs'),'--formulas','--tools',tool,'--verify',...args],{encoding:'utf8',timeout:35000});
    assert.equal(r.status,0,r.stderr);
    return JSON.parse(r.stdout);
  };
  const first=cli('--recipe-out',recipe,input,tool,address);
  assert.equal(first.total,3);assert(first.verification.identical);
  assert.deepEqual(JSON.parse(fs.readFileSync(recipe)).steps,[{tool,args:{address}}]);
  const batch=cli('batch',recipe,input);
  assert.deepEqual(batch.files[0].steps[0].spill,{state:'blocked',rows:6,columns:3,total:3});
  assert.doesNotMatch(JSON.stringify(batch),/private|Sales|C3|12345|internal/);
  assert.deepEqual(fs.readFileSync(input),bytes);
});

test('Space suggestions stay on one tab, respect hidden and annotated cells and have no write authority',()=>{
  const s=open(),address='Sales!A1',args={address,suggestSpace:true};
  for(const query of ['Find space for A1','Where can A1 spill?','Find room for this spill','¿Dónde cabe A1?','Busca espacio para A1']){
    assert.deepEqual(s.planQuestion(address,query),{tool,args},query);
  }
  assert.equal(s.call(tool,args).space,'Sales!A8:C13'); // E1 is occupied, try below.
  assert(!('space' in s.call(tool,{address})));
  assert.throws(()=>s.call(tool,{...args,apply:true}),/Invalid arguments/);
  assert.throws(()=>s.call(tool,{...args,suggestSpace:1}),/Invalid arguments/);
  assert.throws(()=>s.planQuestion(address,'Find room for Other!A1'),/selected sheet/);
  assert.equal(inspect(sample({notes:{C13:'private'}}),address,args).space,'Sales!I1:K6');
  assert.equal(inspect(sample({hiddenRows:[7]}),address,args).space,'Sales!I1:K6');
  assert.equal(inspect(sample({protection:{sheet:true}}),address,args).space,null);
  assert.equal(inspect(sample({rows:[['=SEQUENCE(5,4)'],['note']]}),address,args).space,'Sales!F1:I5');
  assert(!('space' in inspect(sample({rows:[['=SEQUENCE(2)']],merges:[]}),address,args)));
});

test('A three-column result off the grid keeps its shape without enumerating or suggesting cells',()=>{
  const data=sample({rows:[['=Other!H:J'],[],['','=SUMPRODUCT(Other!A:A=Other!A1)*Other!H:J','','=B3']],merges:[]});
  const s=open(data,{formulas:true,tools:[tool,'read_range']});
  assert.equal(s.call('read_range',{range:'Sales!B3'}).cells[0].value,'#SPILL!');
  const edge=s.call(tool,{address:'Sales!B3',suggestSpace:true});
  assert.equal(edge.state,'edge');assert.equal(edge.total,0);assert.equal(edge.space,null);
  assert.deepEqual([edge.overflowRows,edge.overflowColumns],[2,0]);
  assert.match(edge.note,/2 rows past the worksheet edge/);assert.match(edge.note,/250,000-cell/);
  assert.deepEqual([edge.rows,edge.columns,edge.cells],[1048576,3,3145728]);
  assert(!('range' in edge));
  const capacity=s.call(tool,{address:'Sales!A1'});
  assert.equal(capacity.state,'capacity');assert.equal(capacity.range,'Sales!A1:C1048576');
  assert.equal(s.call(tool,{address:'Sales!D3'}).state,'unknown');
  const inquiry=open(data,{formulas:true,tools:[tool,'trace_issues','investigate','check_links']})
    .call('investigate',{address:'Sales!B3'});
  const spill=inquiry.trail.find(step=>step.action==='spill').result;
  assert.equal(inquiry.lead,'spill');
  assert.deepEqual([spill.origin,spill.overflowRows,spill.overflowColumns],['Sales!B3',2,0]);
  assert.equal(spill.note,edge.note);
});
