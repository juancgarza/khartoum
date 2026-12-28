'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict'),create=require('../dist/workbook.cjs');
const now=46383.25,kind='khartoum',range='Sales!A1:D1',address='Sales!C1';
const preview='preview_inputs',watch=[address,'Sales!D1'];
const grant={formulas:true,tools:['overview','read_range',preview,'check_cells']};
function data(amount='1.235',enabled=true,units='2',more={}){
  const calculation={mode:'auto',iterate:false,count:100,delta:.001,...(enabled?{precisionAsDisplayed:true}:{})};
  const s={name:'Sales',rows:[[amount,units,'=A1*B1','=C1*100']],styles:{A1:{numFmt:'0.00'},C1:{numFmt:'0.00'}},...more};
  return Buffer.from(JSON.stringify({name:'Sales',index:0,sheets:[s],calculation}));
}
function open(input=data(),previous){
  const access=previous?{...grant,tools:[...grant.tools,'explain_change']}:grant;
  return create().openWorkbook(input,kind,'Sales',access,now,previous&&{kind,name:'Prior',source:previous});
}
const receipt={format:'khartoum.recipe/v1',steps:[{tool:'check_cells',args:{checks:[{address,expected:3.72}]}}]};
const edit=(r,address,value)=>r.call(preview,{edits:[{address,value}],watch});
test('Granted reads, watched values and rechecked proposals share the effective precision',()=>{
  const r=open(),read=()=>r.call('read_range',{range}).cells.map(c=>c.value);
  assert.equal(r.call('overview').precisionAsDisplayed,true);
  assert.deepEqual(read(),[1.24,2,2.48,248]);
  const review=edit(r,'Sales!B1',3);
  assert.deepEqual(review.outputs.map(c=>c.after.value),[3.72,372]);
  assert.equal(review.changed,3);assert.equal(r.checkPlan(review.proposal,receipt).edits,1);
  assert.deepEqual(read(),[1.24,2,2.48,248]);
  const full=open(data('1.235',false));
  assert.equal(full.call('overview').precisionAsDisplayed,undefined);
  assert.equal(full.call('read_range',{range}).cells[2].value,2.47);
});
test('Refuse both overwriting a rounded literal and proposing an edit that would be rounded, including replay',()=>{
  const input='Sales!A1',r=open(data('1.24'));
  assert.throws(()=>edit(open(),input,1.3),/extra digits/);
  assert.throws(()=>edit(r,input,1.305),/precision/);
  const good=edit(r,input,1.3);
  assert.equal(good.outputs[0].after.value,2.6);
  assert.deepEqual(good.proposal.edits,[{address:input,from:1.24,to:1.3}]);
  assert.equal(r.checkPlan(good.proposal,receipt).edits,1);
  assert.throws(()=>open().checkPlan(good.proposal,receipt),/extra digits/);
  assert.throws(()=>edit(r,input,1.300000000000002),/precision/);
});
test('Change explanations require compatible calculation precision in both sources',()=>{
  const before=data('1.235',false),current=data();
  assert.throws(()=>open(current,before).call('explain_change',{address}),/same calculation precision/);
  const result=open(data('1.235',true,'3'),current).call('explain_change',{address,includeValues:true});
  assert.equal(result.earlier,2.48);assert.equal(result.current,3.72);
});
test('Input precision follows row and column settings, including explicit General',()=>{
  const r=open(data('1.258',true,'2.56',{
    styles:{A1:{numFmt:'General'}},columnStyles:{1:{numFmt:'0.0'}},rowStyles:{0:{numFmt:'0.00'}}
  }));
  assert.deepEqual(r.call('read_range',{range}).cells.map(c=>c.value),[1.258,2.56,3.22,322]);
  assert.equal(edit(r,'Sales!A1',1.234).outputs[0].after.value,3.16);
});
