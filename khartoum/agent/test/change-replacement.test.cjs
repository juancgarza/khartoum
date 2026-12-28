'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict'),create=require('../dist/workbook.cjs');
const kind='khartoum',address='Box!D1',tool='explain_change',preview='preview_restore',args={address,includeReplacement:true};
const grant={formulas:true,tools:[tool,preview,'compare_range','check_cells','preview_inputs']};
const full={...args,includeValues:true},now=46383.25;
function sheet(rows,options={},name='Box'){return {name,rows,styles:{},...options}}
const f='=B1+C1',before=['2','=A1*10','1',f],after=['4','90','8',f];
function open(left=before,right=after,a={},b={},tabs=[],scope=grant){
  const src=(row,extra)=>Buffer.from(JSON.stringify({name:'Box',index:0,sheets:[sheet([row],extra),...tabs]}));
  return create().openWorkbook(src(right,b),kind,'Later',scope,now,{kind,source:src(left,a),name:'Earlier'});
}
test('A typed override is one separately authorized factor with the full formula closure on both sides',()=>{
  const r=open();
  for(const request of [{address},{address,includeFormula:true}])assert.throws(()=>r.call(tool,request),/replaced/);
  const hidden=r.call(tool,args);
  assert.equal(hidden.replacement,'removed');
  assert.doesNotMatch(JSON.stringify(hidden),/earlierType|currentType|trials|effect|=A1|90|98/);
  const d=r.call(tool,full);
  assert.equal(d.revisedFormula,'Box!B1');
  assert.deepEqual([d.earlier,d.current,d.inputs,d.cells,d.formulas,d.calculations,d.orders,d.difference],
    [21,98,3,4,1,16,6,77]);
  assert(d.trials.every(t=>t.earlierResult===t.result));
  const lookup=Object.fromEntries(d.items.map(i=>[i.address,i]));
  const v=lookup['Box!B1'];
  assert.deepEqual([v.earlierType,v.currentType,v.earlier,v.current,v.effect,v.low,v.high,v.reverted],
    ['formula','number',null,null,60,50,70,48]);
  assert.deepEqual(lookup['Box!A1'].path,['Box!A1','Box!B1',address]);
  assert.equal(lookup['Box!A1'].effect,10);assert.equal(lookup['Box!C1'].effect,7);
  const reverse=open(after,before).call(tool,full);
  assert.deepEqual([reverse.replacement,reverse.revisedFormula,reverse.formulas],['added','Box!B1',2]);
  for(const item of reverse.items)assert.equal(item.effect,-lookup[item.address].effect);
  assert.equal(r.call('compare_range',{range:'Box!B1'}).items[0].kind,'formula_removed');
  assert.deepEqual(d,r.call(tool,full));
});
test('A target can restore an independent input but cannot overwrite a formula or reinsert a deleted expression',()=>{
  const r=open(),request={...args,goal:91};
  const p=r.call(preview,request);
  assert.deepEqual([p.search.status,p.search.result,p.search.considered,p.search.replacement,p.search.revisedFormula],
    ['proposed',91,4,'removed','Box!B1']);
  assert.deepEqual(p.inputs,[{address:'Box!C1',from:8,to:1}]);
  assert.deepEqual(p.checks.steps[0].args.checks,[{address:'Box!C1',expected:1},{address:'Box!A1',expected:4},{address,expected:91}]);
  assert.equal(r.call(preview,{...args,goal:48}).search.status,'unreachable');
  assert.throws(()=>r.call(preview,{...request,allow:['Box!B1']}),/distinct changed/);
  assert.throws(()=>open(after,before).call(preview,{...request,allow:['Box!B1']}),/distinct changed/);
  assert.equal(r.call('check_cells',{checks:[{address,expected:98}]}).ok,true);
  assert.throws(()=>r.call(tool,{...full,source:'=2+2'}),/arguments/);
  assert.throws(()=>open(before,after,{}, {},[],{tools:[tool]}),/formula/);
});
test('A blank or private literal in place of an expression stays private in both directions',()=>{
  const root='=IF(ISNUMBER(B1),B1+C1,C1)';
  for(const [value,type] of [['','blank'],['NEVER-SHARE-THIS','text'],['FALSE','logical']]){
    const a=['2','=A1*10','1',root],b=['2',value,'1',root];
    for(const [from,to,mode] of [[a,b,'removed'],[b,a,'added']]){
      const r=open(from,to);
      const data=r.call(tool,full);
      assert.deepEqual([data.replacement,data.inputs,data.canRestore,Math.abs(data.difference)],[mode,1,false,20]);
      assert.deepEqual([data.items[0].earlier,data.items[0].current],[null,null]);
      assert.equal(data.items[0][mode==='removed'?'currentType':'earlierType'],type);
      assert.doesNotMatch(JSON.stringify(data),/NEVER|=IF|FALSE|=A1/);
      assert.equal(r.call(preview,args).proposal,null);
    }
  }
});
test('Dormant, hidden, protected and nonlocal replacements, extra edits and array changes cannot escape the grant',()=>{
  const both={...full,includeFormula:true},row=(formula,c='8')=>['4',formula,c,f];
  for(const b of [{hiddenCols:[0]},{styles:{A1:{numFmt:';;;'}}},{styles:{B1:{numFmt:';;;'}}}]){
    for(const [from,to] of [[before,after],[after,before]])assert.throws(()=>open(from,to,{},b).call(tool,both),/visible|traceable/);
  }
  const hidden=sheet([['123']],{},'Private');
  const ref=row('=IF(A1>0,A1,Private!A1)');
  assert.throws(()=>open(ref,after,{}, {},[hidden],{...grant,sheets:['Box']}).call(tool,both),
    e=>/traceable|visible|arithmetic/.test(e.message)&&!/Private|123/.test(e.message));
  assert.throws(()=>open(row('=INDIRECT("A1")'),after).call(tool,both),/traceable/);
  assert.throws(()=>open(row('=RAND()+A1'),after).call(tool,both),/traceable/);
  assert.throws(()=>open(before,row('=A1/2')).call(tool,full),/formula changed/);
  assert.throws(()=>open(before,row('90','=A1*2')).call(tool,both),/one formula/);
  assert.throws(()=>open(['=C1*2',...before.slice(1)],after).call(tool,both),/additional formula/);
  assert.throws(()=>open(before,[...after.slice(0,3),'98']).call(tool,both),/numeric formula/);
  assert.throws(()=>open(before,row('=SEQUENCE(2)')).call(tool,both),/arrays or spills/);
  assert.throws(()=>open(row('=1/A1'),['0','5','8',f]).call(tool,both),/every combination/);
  assert.throws(()=>open(before,row('#REF!')).call(tool,both),/numeric formula|literal|visible/);
});
