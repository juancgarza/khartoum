'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict'),create=require('../dist/workbook.cjs');
const address='Plan!A1',kind='khartoum',tool='explain_change',args={address,includeValues:true};
function open(left,right,extra={}){
  const grant={formulas:true,tools:[tool,'explain_formula','preview_restore'],...extra};
  return create().openWorkbook(right,kind,'Later',grant,46383.25,{source:left,kind,name:'Earlier'});
}
const sheet=(name,rows,extra={})=>({name,rows,styles:{},...extra});
const file=(sheets,names=[])=>Buffer.from(JSON.stringify({name:'Show',sheets,index:0,names}));
const formula='=SUM(Prices)+MAX(Prices)',source="='Unit fees'!$A$1:$A$2";
function named({n='3',f=formula,reverse=false,definition=source,scope,hidden=false,tab={},extras=[]}={}){
  const tabs=[sheet('Plan',[[f]]),sheet('Unit fees',[[n,'2'],['4','6']],tab)];
  const name={name:'Prices',formula:definition,hidden,scope};
  return file(reverse?tabs.reverse():tabs,[name,...extras]);
}
test('Visible fixed names may link tabs across reordered files. Agent transcripts still withhold expanded definitions',()=>{
  for(const global of [true,false]){
    const a=named({scope:global?undefined:0}),b=named({n:'10',reverse:true,scope:global?undefined:1});
    const r=open(a,b),data=r.call(tool,args);
    assert.deepEqual([data.earlier,data.current,data.inputs,data.cells,data.items[0].effect],[11,24,1,3,13]);
    assert.deepEqual(data.items[0].path,["'Unit fees'!A1",address]);
    assert.doesNotMatch(JSON.stringify(data),/Prices|SUM|MAX|\$/);
    assert.equal(r.call('explain_formula',{address}).limited,true);
    const proposal=r.call('preview_restore',{address});
    assert.deepEqual(proposal.inputs,[{address:"'Unit fees'!A1",from:10,to:3}]);
  }
});
test('A revised formula must prove both name bindings even on an inactive branch',()=>{
  const next={n:'10',f:'=SUM(Prices)+MIN(Prices)'};
  const data=open(named(),named(next)).call(tool,{...args,includeFormula:true});
  assert.deepEqual([data.earlier,data.current,data.revisedFormula,data.combinations],[11,18,address,4]);
  const simple=named({f:'=1+2',hidden:true}),active=named({f:'=IF(TRUE,1,SUM(Prices))'});
  assert.throws(()=>open(simple,active).call(tool,{...args,includeFormula:true}),/traceable/);
  const a=named({f:"=SUM(Prices)+SUM('Unit fees'!A1:B2)"});
  const moved=named({n:'10',f:"=SUM(Prices)+SUM('Unit fees'!A1:B2)",definition:"='Unit fees'!$B$1:$B$2"});
  // Same union, different bindings. The match must be structural.
  assert.throws(()=>open(a,moved).call(tool,args),/references changed/);
  assert.throws(()=>open(named(),named({scope:0,n:'10'})).call(tool,args),/references changed/);
});
test('Hidden names, out-of-scope addresses, masked values and computed, chained and relative definitions fail closed',()=>{
  const deny=error=>/traceable|visible|numeric|accessible/.test(error.message)&&!/Prices|Unit fees|\$A|PRIVATE/.test(error.message);
  for(const settings of [{hidden:true},{definition:"='Unit fees'!A1:A2"},{definition:'=IF(TRUE,3,"PRIVATE")'},
      {definition:"=ABS('Unit fees'!$A$1)"},{definition:"='Unit fees'!$A$1+0"},{definition:'=Another',extras:[{name:'Another',formula:source}]},
      {tab:{hidden:true}},{tab:{hiddenRows:[0]}},{tab:{styles:{A1:{numFmt:';;;'}}}}]){
    assert.throws(()=>open(named(settings),named({n:'10'})).call(tool,args),deny);
  }
  assert.throws(()=>open(named(),named({n:'10'}),{sheets:['Plan']}).call(tool,args),deny);
});
function table(f,amount='7',extra={},cols=['Sales','Promo']){
  const t={name:'Shows',columns:cols.map(name=>({name})),header:true,totals:false,range:[0,0,1,2]};
  return file([sheet('Plan',[[f]]),sheet('Box',[cols,['3','2'],[amount,'5']],{tables:[t],...extra})]);
}
test('A structured revision verifies both sets of table columns outside the target and refuses an ungranted or moved field',()=>{
  const first='=SUM(Shows[Sales])',second='=SUM(Shows[Sales])-SUM(Shows[Promo])';
  const a=table(first),b=table(second,'8'),call=(x,y,scope)=>open(x,y,scope).call(tool,{...args,includeFormula:true});
  const r=call(a,b);assert.deepEqual([r.earlier,r.current,r.inputs,r.cells,r.revisedFormula],[10,4,2,5,address]);
  assert.doesNotMatch(JSON.stringify(r),/Shows|Sales|Promo|SUM/);
  assert.deepEqual(r.items.map(v=>v.effect),[-7,1]);
  assert.throws(()=>call(a,b,{sheets:['Plan']}),/visible|traceable/);
  for(const extra of [{hiddenRows:[0]},{hiddenCols:[1]},{styles:{B2:{numFmt:';;;'}}}])
    assert.throws(()=>call(table(first,'7',extra),b),/visible|traceable/);
  assert.throws(()=>call(a,table(second,'8',{},['Promo','Sales'])),/references changed/);
});
test('Worksheet text, order statistics, array revisions and pure numeric constants can change without executing caller text',()=>{
  const check=(f,g,a,b)=>{
    const wrap=formula=>file([sheet('Plan',[[formula,'PRIVATELY','1','3','3']])]);
    const r=open(wrap(f),wrap(g)).call(tool,{...args,includeFormula:true});
    assert.deepEqual([r.earlier,r.current,r.inputs,r.items[0].effect],[a,b,1,b-a]);
    assert.doesNotMatch(JSON.stringify(r),/PRIVATE|LEN|SMALL|UNIQUE/);
  };
  check('=LEN(B1)','=LEN(TRIM(LEFT(B1,3)))',9,3);
  check('=SMALL(C1:E1,1)','=LARGE(C1:E1,1)',1,3);
  check('=COUNT(C1:E1)','=COUNT(UNIQUE(C1:E1,TRUE))',3,2);
  check('=1+2','=1+2+4',3,7);
});

test('Range dimensions can include the target in a revised formula without granting value dependencies on itself',()=>{
  const version=f=>file([sheet('Plan',[[f,'4']])]);
  const pair=(f,g)=>open(version(f),version(g)).call(tool,{...args,includeFormula:true});
  const d=pair('=B1','=B1+COLUMNS(A1:B1)');
  assert.equal(d.difference,2);
  const withConstant=pair('=B1','=B1+SUM({1,2;3,4})');
  assert.equal(withConstant.difference,10);
  for(const g of ['=COLUMNS(A1:B1)+IF(TRUE,B1,A1)','=IF(TRUE,B1,ROWS(A1:B1+1))','=IF(TRUE,B1,SUM(A1:B1))']){
    assert.throws(()=>pair('=B1',g),/arithmetic|numeric formula|visible number/);
  }
});
