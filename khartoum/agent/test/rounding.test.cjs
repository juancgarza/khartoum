'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const create=require('../dist/workbook.cjs'),batch=require('../../web/agent-batch.js');
const tool='check_rounding',request={range:'Fees!B2:B4',target:'Ledger!B2'},named={table:'Charges',field:'Fee'};
const job=args=>({format:'khartoum.recipe/v1',steps:[{tool,args}]});
const proposal={table:'Charges',name:'Billed',left:'Fee',operation:'round',digits:2,format:'currency',total:'sum'};
function example(){
  const fees={name:'Fees',rows:[['Ticket','Fee'],['Private one','0.825'],['Private two','=10*8.25%'],
    ['Private three','0.825'],['Total','=SUM(B2:B4)']],styles:{},columnStyles:{1:{numFmt:'"$"0.00'}},
    tables:[{name:'Charges',columns:[{name:'Ticket'},{name:'Fee'}],header:true,totals:true,range:[0,0,1,4]}]};
  const ledger={name:'Ledger',rows:[['Ref','Posted'],['A','2.48']],styles:{}};
  return {name:'Cents',index:1,sheets:[fees,ledger]};
}
function reader(w=example(),grant={}){
  return create().openWorkbook(Buffer.from(JSON.stringify(w)),'khartoum','Cents',grant,46383.25);
}
test('The rounding check compares both policies against a granted total and pages contributing addresses',()=>{
  const s=reader(example(),{tools:[tool]}),check=args=>s.call(tool,{...request,...args});
  const a=check({limit:2}),b=check({offset:a.next,limit:2});
  assert.deepEqual([a.matches,a.changed,a.numbers,a.hidden,a.next,a.ok,b.next],['once',3,3,0,2,false,null]);
  assert.deepEqual([...a.items,...b.items].map(x=>x.address),['Fees!B2','Fees!B3','Fees!B4']);
  assert.doesNotMatch(JSON.stringify(a),/Private|0\.825|2\.49|2\.48|8\.25|amounts/);
  assert.equal(check({basis:'lines'}).ok,false);
  assert.equal(check({basis:'once'}).ok,true);
  const detail=check({showAmounts:true});
  assert.deepEqual(detail.amounts,{lines:2.49,once:2.48,delta:.01,target:2.48});
  assert.deepEqual(s.call(tool,{...named,target:request.target,showAmounts:true}),detail);
  assert.equal(s.call(tool,{...named,places:1}).matches,'different');
  assert.equal(s.call(tool,{...named,places:3}).matches,'equal');
  assert.equal(check({target:'Fees!B5'}).targetChanged,true);
  assert.equal(check({offset:7}).ok,false);
  assert.equal(s.recipes.assertions(job(request)).length,1);
});
test('Only fully accessible sources are allowed and the check cannot call itself a pass with a missing target',()=>{
  const s=reader();
  for(const bad of [{},{...named,range:request.range},{range:'Fees!B3:A5'},{range:'Fees!A2:B3'},{field:'B',range:'Fees!A1'},
    {table:'Charges'},{...named,field:'Bad'}, {...named,places:7},{...named,places:-1},{...named,basis:'once'},
    {range:'Fees!A1:A100001'},{...named,target:'Fees!B3'},{...named,showAmounts:1},{...named,visibleOnly:true}])
    assert.throws(()=>s.call(tool,bad));
  assert.throws(()=>s.recipes.validate(job({...named,basis:'lines'})));
  assert.throws(()=>reader(example(),{sheets:['Ledger']}).call(tool,named));
  assert.throws(()=>reader(example(),{sheets:['Fees']}).call(tool,request));
  assert.throws(()=>reader(example(),{tools:['overview']}).call(tool,request));
  for(const settings of [{hiddenRows:[1]},{hiddenCols:[1]},{filters:[{x:0,include:['Private two']}]},{hidden:true}]){
    const w=example();Object.assign(w.sheets[0],settings);
    assert.throws(()=>reader(w).call(tool,named));
  }
  const missing=s.call(tool,{...request,target:'Ledger!C2',showAmounts:true});
  assert.equal(missing.matches,'incomplete');assert.equal(missing.badTarget,true);
  assert.equal(missing.amounts,undefined);
  assert.deepEqual(missing.items[0],{address:'Ledger!C2',kind:'invalid_target'});
});
test('True blanks, text, date serials, booleans, errors and hidden zeros are distinct',()=>{
  const w=example(),s=w.sheets[0];
  s.rows[1][1]='';s.rows[2][1]="'0.825";s.rows[3][1]='=1/0';
  s.rows.push(['','TRUE'],['','0'],['','45000'],['','=""']);
  s.styles.B8={numFmt:'yyyy-mm-dd'};s.hideZeros=true;
  const a=reader(w).call(tool,{range:'Fees!B2:B9',showAmounts:true});
  assert.equal(a.matches,'incomplete');assert.equal(a.amounts,undefined);
  assert.deepEqual([a.numbers,a.blanks,a.errors,a.invalid,a.hidden],[1,1,2,4,1]);
  assert.deepEqual(a.items.filter(x=>x.kind==='invalid').map(x=>x.address),['Fees!B3','Fees!B6','Fees!B8','Fees!B9']);
  assert.equal(a.items.find(x=>x.kind==='hidden').address,'Fees!B7');
  assert.equal(reader(w).call(tool,{range:'Fees!B2'}).ok,false);
});
test('A suppressed amount is included in arithmetic but prevents a pass, even with a conditional full-column mask',()=>{
  const w=example();
  w.sheets[0].styles.B2={numFmt:';;;'};
  w.sheets[0].rules=[{range:[1,0,1,1048575],rule:{type:'Formula',formula:'ROW()=3',format:{numFmt:';;;'}}}];
  w.sheets[1].styles.B2={numFmt:'[>1];0.00'};
  const a=reader(w).call(tool,{...request,basis:'once',showAmounts:true});
  assert.deepEqual([a.ok,a.hidden,a.hiddenTarget,a.matches,a.amounts.once],[false,2,true,'once',2.48]);
  assert.deepEqual(a.items.map(x=>x.kind),['hidden_target','hidden_rounded','hidden_rounded','rounded']);
});
test('Review a live rounded column without writing it. Projected checks cannot pass against a missing field',()=>{
  const w=example(),s=reader(w,{formulas:true}),r=s.call('preview_column',proposal);
  assert.equal(r.formula,'=ROUND([@Fee],2)');assert.equal(r.preview[2].result.value,.83);
  const checks=job({...named,field:'Billed',target:'Fees!C5'});
  checks.steps.push({tool,args:{...named,target:'Fees!C5',basis:'lines',showAmounts:true}});
  const review=s.checkPlan(r.proposal,checks);
  assert.equal(review.before.checks.failed,2);assert.equal(review.after.checks.passed,2);
  assert.equal(review.before.steps[0].result.missing,true);
  assert.equal(review.after.steps[1].result.amounts.target,2.49);
  assert.equal(s.call('read_range',{range:'Fees!C5'}).cells[0].type,'blank');
  assert.equal(s.call(tool,request).matches,'once');
  const noDigits={...proposal};delete noDigits.digits;
  for(const q of [noDigits,{...proposal,value:2},{...proposal,right:'Fee'}])assert.throws(()=>s.call('preview_column',q));
});
test('Batch summaries verify both runs while keeping names, values and formulas out of the default receipt',()=>{
  const run=locations=>batch.run(()=>reader(),job({...request,showAmounts:true}),{index:1,verify:true,locations});
  const r=run(false);
  assert.equal(r.verification.identical,true);assert.equal(r.status,'review');
  assert.equal(r.steps[0].matches,'once');
  assert.doesNotMatch(JSON.stringify(r),/Fees|Ledger|0\.825|2\.49|2\.48|8\.25|amounts|B[234]/);
  assert.deepEqual(run(true).steps[0].issues[0],{address:'Fees!B2',kind:'rounded'});
});

test('Rounding questions compile to bounded operations with exact fields and no silent target changes',()=>{
  const s=reader(example(),{formulas:true}),ask=q=>s.planQuestion('Charges',q);
  for(const text of ["Why don't the amounts in B2:B4 add up to B5?",'¿Por qué no cuadran los importes de B2:B4 con B5?',
    'Check rounding in B2:B4 against B5 to 2 decimals']){
    const plan=ask(text);
    assert.deepEqual(plan,{tool,args:{range:'Fees!B2:B4',target:'Fees!B5',places:2,showAmounts:true}});
    assert.equal(s.call(plan.tool,plan.args).matches,'once');
  }
  assert.deepEqual(ask('Revisa el redondeo de [Fee] a 3 decimales'),{tool,args:{...named,places:3,showAmounts:true}});
  assert.equal(ask('Check rounding for Fee against B5').args.target,'Fees!B5');
  for(const text of ['Round Fee to 2 decimals as Billed','Redondea [Fee] a 2 decimales como Billed','Add Billed as ROUND(Fee,2)']){
    const plan=ask(text);
    assert.deepEqual(plan,{tool:'preview_column',args:{table:'Charges',name:'Billed',digits:2,left:'Fee',operation:'round',format:'number'}});
  }
  for(const q of ['Check rounding for Fee against Other!B2','Check rounding for Fee to 8 decimals','Check rounding for NoSuch',
    'Round Fee to 24 decimals as Billed'])assert.throws(()=>ask(q));
});

test('Worksheet cancellation fails a check even when the corrected totals agree with each other',()=>{
  const w=example();
  [9000000000000,.0049,-9000000000000].forEach((n,i)=>w.sheets[0].rows[i+1][1]=String(n));
  const session=reader(w);
  const r=session.call(tool,{...named,showAmounts:true});
  assert.deepEqual([r.matches,r.drift,r.ok],['equal',true,false]);
  assert.deepEqual(r.amounts,{lines:0,once:0,delta:0,sheetLines:0,sheetOnce:.01});
  const brief=session.call(tool,named);
  assert.equal(brief.amounts,undefined);assert.equal(brief.drift,true);
  const report=batch.run(()=>reader(w),job(named),{verify:true,index:1});
  assert.equal(report.status,'review');assert.equal(report.steps[0].drift,true);
  assert.doesNotMatch(JSON.stringify(report),/0\.01|0\.0049|900000/);
});
