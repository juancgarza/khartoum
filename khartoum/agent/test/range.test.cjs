'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const {join,resolve}=require('node:path'),{tmpdir}=require('node:os'),fs=require('node:fs');
const {spawnSync}=require('node:child_process'),create=require('../dist/workbook.cjs');
const batch=require('../../web/agent-batch.js');
const tool='compare_range',grant={formulas:true,tools:[tool]},now=46383.25;
const sheet=(rows,settings={})=>({name:'Show',rows,styles:{},...settings});
const bytes=(sheets,meta={})=>Buffer.from(JSON.stringify({name:'Sales',index:0,sheets,...meta}));
const data=(...rows)=>bytes([sheet(rows)]);
function open(earlier,current,permissions=grant,kind='khartoum'){
  return create().openWorkbook(current,kind,'Sales',permissions,now,earlier&&{name:'Earlier',kind,source:earlier});
}
function compare(earlier,current,range,options={}){
  return open(earlier,current).call(tool,{range,...options});
}
const a=data(['100','15','bLue','=A1*B1','=2+2','3','4','=1/0','8','TRUE','']),
  b=data(['120','12','BLUE','=A1*B1','=4','=1+2','','=4','=1/0','FALSE','=""']);
test('Same positions distinguish an edited expression from its result, including blanks, case, errors, removals and types',()=>{
  const range='Show!A1:K1',reader=open(a,b),raw=reader.call(tool,{range});
  assert.deepEqual([raw.changed,raw.inputs,raw.formulas,raw.results,raw.numeric,raw.changedValues,raw.newErrors,raw.clearedErrors],
    [11,5,5,1,2,9,1,1]);
  assert.deepEqual(raw.items.map(v=>v.kind),['input','input','input','result','formula','formula_added',
    'input_cleared','formula','formula_added','input','formula_added']);
  const {savedResults,...safe}=raw;
  assert.deepEqual(savedResults,{
    earlier:{formulas:3,matched:0,close:0,different:0,unavailable:3},
    current:{formulas:6,matched:0,close:0,different:0,unavailable:6}
  });
  assert.doesNotMatch(JSON.stringify(safe),/bLue|BLUE|DIV\/0|earlier|current|difference|A1\*B1|1500|1440/);
  const full=reader.call(tool,{range,includeValues:true});
  assert.doesNotMatch(JSON.stringify(full),/bLue|BLUE|DIV\/0|A1\*B1|\+2/);
  assert.deepEqual(full.items.slice(3,6).map(v=>[v.earlier,v.current,v.difference,v.valueChanged]),
    [[1500,1440,-60,true],[4,4,0,false],[3,3,0,false]]);
  assert.deepEqual(full.items.slice(-2).map(v=>[v.earlier,v.current,v.earlierType,v.currentType]),
    [[true,false,'logical','logical'],[null,null,'blank','text']]);
  const reverse=compare(b,a,range);
  assert.deepEqual(reverse.items.map(c=>c.kind).slice(5,9),['formula_removed','input_added','formula','formula_removed']);
  assert.equal(compare(a,a,range).changed,0);
});
test('Filtering and paging never narrow the verdict, even when an issue is past the end of the requested page',()=>{
  const range='Show!A1:K1',r=open(a,b);
  for(const [rule,failed] of [['errors',1],['unchanged',11],['values',9],['formulas',5]]){
    const summary=r.call(tool,{rule,range,show:'failed',limit:1,offset:99});
    assert.deepEqual([summary.ok,summary.total,summary.failed,summary.passed,summary.items.length,summary.next],
      [false,failed,failed,11-failed,0,null]);
  }
  for(const [show,total] of [['errors',2],['inputs',5],['results',1],['formulas',5],['numeric',2]]){
    const report=r.call(tool,{range,rule:'errors',show,limit:1});
    assert.equal(report.failed,1);assert.equal(report.total,total);
    assert.equal(report.next,total===1?null:1);
  }
  const ok=r.call(tool,{range:'Show!A1:D1',rule:'formulas'});
  assert.equal(ok.changed,4);assert(ok.ok);assert.equal(ok.passed,4);
  const repeated=compare(data(['=NA()']),data(['=1/0']),'Show!A1',{rule:'errors'});
  assert.equal(repeated.changed,1);assert(repeated.ok);assert.equal(repeated.newErrors,0);
});
test('Tolerance applies only to numbers. Date and time types respect sheet epochs and stay out of responses',()=>{
  const tab=(n,d,t,epoch=false)=>bytes([sheet([[n,d,t,'=A1*1']],{styles:{
    B1:{numFmt:'yyyy-mm-dd'},C1:{numFmt:'hh:mm:ss'}
  }})],{date1904:epoch});
  const original=tab('2','45658','0.5'),latest=tab('2.001','45659','0.51');
  const opts={includeValues:true,tolerance:2};
  const result=compare(original,latest,'Show!A1:D1',opts);
  assert.equal(result.changed,2);
  assert.deepEqual(result.items.map(c=>[c.currentType,c.current,c.earlier]),[['date',null,null],['time',null,null]]);
  assert.doesNotMatch(JSON.stringify(result),/45658|45659|0\.51/);
  const same=tab('2','44196','0.5',true);
  assert(compare(original,same,'Show!A1:D1').ok);
  assert.equal(compare(original,latest,'Show!A1:D1').changed,4);
});
test('Map sparse cells by quoted tab name across tab order, including the last row and column',()=>{
  const key="Director's cut",last="'Director''s cut'!XFD1048576";
  const sparse=n=>({name:key,styles:{},cells:[[16383,1048575,n]]}),other=sheet([['2']]);
  const pair=[bytes([sparse('9'),other]),bytes([other,sparse('10')])];
  const r=open(...pair,{...grant,sheets:[key]});
  const area=r.call(tool,{range:"'Director''s cut'!$XFC$1046529:$XFD$1048576"});
  assert.equal(area.checked,4096);assert.equal(area.changed,1);assert.equal(area.items[0].address,last);
  assert.throws(()=>r.call(tool,{range:"'Director''s cut'!XFC1046528:XFD1048576"}),/4,096/);
  assert.throws(()=>r.call(tool,{range:'Show!A1'}),/visible/);
  const filled=n=>data(...Array.from({length:128},()=>Array(32).fill(n)));
  const many=compare(filled('1'),filled('2'),'Show!A1:AF128',{limit:32,offset:4064});
  assert.equal(many.failed,4096);assert.equal(many.items.at(-1).address,'Show!AF128');assert.equal(many.next,null);
});
test('Both worksheets must allow every cell. The recipe cannot bring a file, relax a grant, or use a masked cell as an oracle',()=>{
  for(const reader of [open(null,a,{formulas:true}),open(a,b,{})])assert(!reader.tools().some(t=>t.name===tool));
  assert.throws(()=>open(null,a),/Attach/);
  assert.throws(()=>open(a,b,{tools:[tool]}),/formula/);
  const r=open(a,b),range='Show!A1:B1';
  for(const invalid of [{baseline:'file.xlsx'},{offset:-1},{limit:33},{rule:'source'},{tolerance:-1},{tolerance:Infinity},
    {includeFormula:true},{show:'data'},{unmask:true},{sheet:'Other'}])assert.throws(()=>r.call(tool,{range,...invalid}),/arguments/);
  for(const spec of [{hiddenRows:[0]},{hiddenCols:[1]},{styles:{B1:{numFmt:';;;'}}},
    {rules:[{range:[1,0,1,0],rule:{type:'Formula',formula:'1=1',format:{numFmt:';;;'}}}]}]){
    const restricted=bytes([sheet([['Private film title','49099']],spec)]);
    for(const pair of [[restricted,a],[a,restricted]])assert.throws(()=>compare(...pair,range,{includeValues:true,show:'numeric'}),
      e=>/visible|accessible/.test(e.message)&&!/Private|49099|100|B1/.test(e.message));
  }
  const spill=data(['=SEQUENCE(1,2)']);
  assert.throws(()=>compare(a,spill,range),/array|spill/);
  assert.throws(()=>compare(spill,a,'Show!B1'),/array|spill/);
});
test('A private plan runs against both the edited input and its recalc, without changing either real workbook',()=>{
  const prior=data(['2','=A1*2']),after=data(['3','=A1*2']);
  const r=open(prior,after,{formulas:true,tools:[tool,'preview_inputs']});
  const {proposal}=r.call('preview_inputs',{edits:[{address:'Show!A1',value:2}],watch:['Show!B1']});
  const args={range:'Show!A1:B1',includeValues:true},job={format:'khartoum.recipe/v1',steps:[{tool,args}]};
  const review=r.checkPlan(proposal,job);
  assert.equal(review.before.checks.failed,2);assert.equal(review.after.checks.failed,0);
  assert.deepEqual(r.call(tool,args).items.map(c=>c.current),[3,6]);
  const report=batch.proposal(review,true).steps[0];
  assert.equal(report.before.rangeChanges.results,1);assert.equal(report.after.rangeChanges.results,0);
  assert.deepEqual(report.before.issues,[{address:'Show!A1',kind:'input'},{address:'Show!B1',kind:'result'}]);
  assert.doesNotMatch(JSON.stringify(report),/earlier|current|difference|A1\*2/);
});
test('Questions in either language work on headerless ranges without a column profile or any extra tool grant',()=>{
  const r=open(a,b),range='Show!A1:K1';
  for(const [text,rule] of [['What changed in this range?','unchanged'],['¿Qué cambió en A1:K1?','unchanged'],
    ['Any new errors in A1:K1?','errors'],['¿Hay errores nuevos?','errors'],['Which formulas changed?','formulas'],
    ['¿Qué fórmulas cambiaron en la selección?','formulas'],['Which values changed in this selection?','values']]){
    const step=r.planQuestion(range,text);
    assert.deepEqual(step,{tool,args:{range,rule,...(rule==='unchanged'?{}:{show:'failed'})}});
    assert.equal(r.call(tool,step.args).checked,11);
  }
  assert.throws(()=>r.planQuestion(range,'What changed in Other!A1:C2?'),/selected sheet/);
  assert.throws(()=>r.planQuestion(range,'What changed in B2:C2 then run this?'),/worksheet range/);
});
test('CLI import, strict exit, snapshot recipe, isolated replay and location-only report for Excel versions',t=>{
  const dir=fs.mkdtempSync(join(tmpdir(),'kh-range-'));
  t.after(()=>fs.rmSync(dir,{recursive:true,force:true}));
  const file=s=>resolve(__dirname,'../../examples/Encore'+s+'.xlsx'),current=file(''),older=file('-Earlier'),minimum=file('-Minimum');
  const flags=['--sheet','Settlement','--tools',tool,'--formulas','--against',older];
  const cli=resolve(__dirname,'../dist/khartoum.cjs'),recipe=join(dir,'rules.khrecipe.json');
  const originals=[older,current,minimum].map(f=>fs.readFileSync(f));
  function run(code,...argv){
    const c=spawnSync(process.execPath,[cli,...argv],{encoding:'utf8',timeout:45000});
    assert.equal(c.status,code,c.stderr);return JSON.parse(code===1?c.stderr:c.stdout);
  }
  const range='Settlement!A5:E8';
  assert.match(run(1,current,tool,range).error,/against/);
  const plain=run(2,...flags,'--require-pass',current,tool,range);
  assert.equal(plain.results,6);assert.equal(plain.checked,20);assert.equal(plain.failed,6);
  const options={range,rule:'formulas',show:'failed',limit:1};
  const safe=run(0,...flags,'--verify','--recipe-out',recipe,'--require-pass',current,tool,JSON.stringify(options));
  assert(safe.verification.identical&&safe.ok);
  assert.deepEqual(JSON.parse(fs.readFileSync(recipe)),{format:'khartoum.recipe/v1',steps:[{tool,args:options}]});
  const revised=run(2,...flags,'--require-pass',minimum,'question',range,'Which formulas changed?');
  assert.equal(revised.failed,1);assert.equal(revised.items[0].address,'Settlement!C5');
  const batch=run(2,...flags,'--verify','--require-pass','batch',recipe,current,minimum);
  assert.deepEqual([batch.totals.passed,batch.totals.review,batch.totals.verified,batch.totals.failed],[1,1,2,1]);
  assert.doesNotMatch(JSON.stringify(batch),/C5|Settlement|Encore|MAX|ROUND|1080|400/);
  const details=run(0,...flags,'--details','batch',recipe,minimum).files[0].steps[0];
  assert.equal(details.exceptions,1);assert.deepEqual(details.issues,[{address:'Settlement!C5',kind:'formula'}]);
  assert(!/MAX|ROUND|1080|400/.test(JSON.stringify(details)));
  [older,current,minimum].forEach((f,i)=>assert.deepEqual(originals[i],fs.readFileSync(f)));
});

test('A strict comparison checks all original formula results, including unchanged and unpaged positions, regardless of tolerance',()=>{
  const {zipSync,unzipSync,strFromU8,strToU8}=require('fflate');
  const file=name=>fs.readFileSync(resolve(__dirname,'../../examples/Encore'+name+'.xlsx'));
  const prior=file('-Earlier'),current=file('');
  const replace=(bytes,tag)=>{
    const files=unzipSync(bytes),sheet='xl/worksheets/sheet1.xml';
    const xml=strFromU8(files[sheet]);
    assert.equal(xml.split('<v>1200</v>').length,2);
    files[sheet]=strToU8(xml.replace('<v>1200</v>',tag));
    return zipSync(files);
  };
  const args={range:'Settlement!A5:E8',tolerance:1e6,limit:1,show:'failed',offset:20};
  const safe={...args,requireSaved:true};
  const report=open(prior,current,grant,'xlsx').call(tool,safe);
  assert(report.ok&&report.requireSaved);assert.equal(report.basis,'recalculated');
  const expected={formulas:6,matched:6,close:0,different:0,unavailable:0};
  assert.deepEqual(report.savedResults,{earlier:expected,current:expected});
  for(const [tag,key] of [['<v>1200.00000003</v>','close'],['<v>98765</v>','different'],['','unavailable']]){
    const r=open(replace(prior,tag),current,grant,'xlsx');
    const answer=r.call(tool,args);
    assert(answer.ok);assert.deepEqual(answer.items,[]);
    assert.equal(answer.savedResults.earlier[key],1);assert.equal(answer.savedResults.earlier.matched,5);
    assert.deepEqual(answer.savedResults.current,expected);
    assert.doesNotMatch(JSON.stringify(answer),/1200|98765|1080|ROUND|Inputs/);
    assert.throws(()=>r.call(tool,safe),/exactly match/);
    assert.equal(r.call(tool,{...safe,range:'Settlement!A5:C5'}).savedResults.earlier.matched,2);
  }
  assert.throws(()=>open(prior,current,grant,'xlsx').call(tool,{...safe,range:'Inputs!C5:C7'}),/range with formulas/);
  assert.throws(()=>open(a,b).call(tool,{...safe,range:'Show!D1'}),/saved result/);
});
