'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict'),create=require('../dist/workbook.cjs');
const kind='khartoum',now=46383.25;
const sheet=(rows,extra={},name='Plan')=>({name,rows,styles:{},...extra});
const file=sheets=>Buffer.from(JSON.stringify({name:'Test',index:0,sheets}));
const open=(before,after,grant={formulas:true})=>create().openWorkbook(file(after),kind,'Later',grant,now,{kind,source:file(before),name:'Earlier'});
const single=(x,extra={})=>[sheet([[x,'=SUM(IF(A1:A3>0,A1:A3,0))'],['-4'],['5']],{arrayTargets:{B1:[1,1]},...extra})];
const block=(x,extra={},formula='=SEQUENCE(2,2,A1)')=>[sheet([[x,formula,'','=C2*4','=SUM(B1#)']],extra)];
const compare=(reader,range,opts={})=>reader.call('compare_range',{range:'Plan!'+range,includeValues:true,...opts});
const explain=(reader,address,opts={})=>reader.call('explain_change',{address:'Plan!'+address,includeValues:true,...opts});
const restore=(reader,address,opts={})=>reader.call('preview_restore',{address:'Plan!'+address,...opts});

test('A fixed single-cell Excel array can explain a change without changing its source',()=>{
  const r=open(single('2'),single('6'));
  const result=explain(r,'B1');
  assert.deepEqual([result.earlier,result.current,result.difference,result.inputs,result.formulas,result.cells],[7,11,4,1,1,4]);
  assert.deepEqual(result.items[0].path,['Plan!A1','Plan!B1']);
  const area=compare(r,'B1');
  assert.deepEqual([area.results,area.numeric,area.formulas,area.inputs],[1,1,0,0]);
  assert.throws(()=>explain(r,'B1',{requireSaved:true}),/saved result/);
  assert.equal(restore(r,'B1').search.result,7);
  // Textually identical expressions can switch evaluation modes.
  const switched=open(single('2'),single('2',{arrayTargets:{}}));
  assert.deepEqual(compare(switched,'B1').items.map(e=>[e.kind,e.valueChanged]),[['formula',false]]);
  assert.throws(()=>explain(switched,'B1'),/formula changed/);
  const explained=explain(switched,'B1',{includeFormula:true});
  const item=explained.items[0];
  assert.deepEqual([item.earlierMode,item.currentMode,item.effect,explained.inputs,explained.revisedFormula],
    ['fixed','regular',0,1,'Plan!B1']);
});
test('A whole array contributes one source. A member is a result, never a candidate for an input edit',()=>{
  for(const settings of [{},{arrayTargets:{B1:[2,2]}}]){
    const reader=open(block('2',settings),block('6',settings));
    const area=compare(reader,'A1:E2',{rule:'formulas'});
    assert.deepEqual([area.checked,area.results,area.numeric,area.formulas,area.inputs,area.failed],[10,6,6,0,1,0]);
    assert.deepEqual(area.items.map(v=>v.kind),['input',...Array(6).fill('result')]);
    assert.deepEqual(area.savedResults.current,{formulas:6,matched:0,different:0,close:0,unavailable:6});
    const child=explain(reader,'C2'),later=explain(reader,'D1'),sum=explain(reader,'E1');
    assert.deepEqual([child.earlier,child.current,child.formulas,child.cells],[5,9,1,3]);
    assert.deepEqual([later.earlier,later.current,later.formulas,later.cells],[20,36,2,4]);
    assert.deepEqual(later.items[0].path,['Plan!A1','Plan!B1','Plan!C2','Plan!D1']);
    assert.deepEqual([sum.earlier,sum.current,sum.formulas,sum.cells,sum.items[0].effect],[14,30,2,6,16]);
    const preview=restore(reader,'C2');
    assert.deepEqual(preview.inputs,[{address:'Plan!A1',from:6,to:2}]);
    assert.deepEqual(preview.outputs[0],{address:'Plan!C2',before:{type:'number',value:9},after:{type:'number',value:5}});
    assert.deepEqual(explain(reader,'C2'),child);
    assert.throws(()=>restore(reader,'C2',{allow:['Plan!C2']}),/changed numeric/);
    assert.doesNotMatch(JSON.stringify([area,preview,explain(reader,'E1',{includeValues:false})]),/SEQUENCE|=SUM|C2\*4/);
    for(const area of ['B1','C2','B1:C1','A2:C2'])assert.throws(()=>compare(reader,area),/complete array or spill/);
    assert.throws(()=>compare(reader,'B1:C2',{requireSaved:true}),/saved result/);
  }
});
test('Array or spill edits and changed footprints are distinct',()=>{
  const a=block('2'),b=block('2',{},'=SEQUENCE(2,2,A1+1)');
  const area=compare(open(a,b),'B1:C2',{rule:'formulas'});
  assert.deepEqual([area.formulas,area.results,area.failed,area.numeric],[1,3,1,4]);
  assert.deepEqual(area.items.map(v=>v.kind),['formula','result','result','result']);
  const c=block('2',{arrayTargets:{B1:[2,2]}});
  const mode=compare(open(a,c),'B1:C2');
  assert.deepEqual([mode.formulas,mode.changedValues,mode.results],[1,0,0]);
  assert.throws(()=>explain(open(a,c),'C2'),/formula changed/);
  const approved=explain(open(a,c),'C2',{includeFormula:true});
  assert.equal(approved.revisedFormula,'Plan!B1');
  assert.deepEqual(approved.items.map(v=>[v.earlierMode,v.currentMode,v.effect]),[['spill','fixed',0]]);
  for(const side of [block('2',{},'=SEQUENCE(1,2,A1)'),block('2',{},'=SEQUENCE(2,1,A1)')]){
    for(const [v,w] of [[a,side],[side,a]]){
      const r=open(v,w);
      assert.throws(()=>compare(r,'A1:E2'),/dimensions and anchor/);
      assert.throws(()=>explain(r,'B1',{includeFormula:true}),/arrays or spills/);
    }
  }
});
test('Even a hidden, filtered or masked sibling off the path stops the comparison',()=>{
  for(const settings of [{hiddenRows:[1]},{hiddenCols:[2]},{styles:{C2:{numFmt:';;;'}}},
    {rules:[{range:[2,1,2,1],rule:{type:'Formula',formula:'1=1',format:{numFmt:';;;'}}}]}]){
    for(const [v,w] of [[block('2'),block('6',settings)],[block('2',settings),block('6')]]){
      const r=open(v,w);
      for(const f of [()=>explain(r,'B1'),()=>explain(r,'E1'),()=>compare(r,'B1:C2'),()=>restore(r,'B1')])
        assert.throws(f,e=>/visible|accessible|traceable/.test(e.message)&&!/SEQUENCE|B1|C2|Plan!|E1/.test(e.message));
    }
  }
});
test('An intermediate mask may neither resize a common spill nor reveal its hidden members',()=>{
  const version=(n,formula,extra)=>[sheet([[n,n,formula,'','=C2*3']],extra)];
  for(const [formula,extra,err] of [
    ['=SEQUENCE(IF(A1=B1,2,3),2,A1)',{},/arrays or spills/],
    ['=SEQUENCE(2,2,A1+B1)',{rules:[{range:[3,1,3,1],rule:{type:'Formula',formula:'A1<>B1',format:{numFmt:';;;'}}}]},/visible/]
  ]){
    const r=open(version('1',formula,extra),version('2',formula,extra));
    assert.equal(compare(r,'C1:D2').results,4);
    for(const a of ['C1','C2','E1']){
      assert.throws(()=>explain(r,a),err);
      assert.throws(()=>restore(r,a),err);
    }
  }
});
test('Spill reads resolve quoted and reordered sheets. Inactive branches require the same grant',()=>{
  const version=(n,formula='=SUM(\'Old #2\'!$B$1#)+LEN("12#")',extra={})=>[
    sheet([[formula]]),sheet([[n,'=SEQUENCE(2,2,A1)']],extra,'Old #2')];
  const r=open(version('2'),version('6').reverse());
  const result=explain(r,'A1');
  assert.deepEqual([result.earlier,result.current,result.difference,result.cells],[17,33,16,6]);
  assert.deepEqual(result.items[0].path,["'Old #2'!A1","'Old #2'!B1",'Plan!A1']);
  const alt="=IF(TRUE,1,SUM('Old #2'!B1#))";
  const a=version('2',alt),b=version('6',alt);
  assert.equal(explain(open(a,b),'A1').cells,6);
  assert.throws(()=>explain(open(a,b,{formulas:true,sheets:['Plan']}),'A1'),/visible|traceable/);
  assert.throws(()=>explain(open(a,version('6',alt,{hiddenCols:[2]})),'A1'),/visible|traceable/);
  for(const expr of ["'Old #2'!C2#","'Old #2'!A1#","('Old #2'!B1)#","'Old #2'!B1:C2#"]){
    const v=version('2','=IF(TRUE,1,SUM('+expr+'))');
    assert.throws(()=>explain(open(v,v),'A1'),/traceable|numeric/);
  }
});
test('The footprint is charged even when only the anchor is requested',()=>{
  const v=[sheet([['=SEQUENCE(4097)']])];
  assert.throws(()=>explain(open(v,v),'A1'),/4,096/);
});

// A minimal package keeps these cache tests independent of ExcelJS and
// lets us include empty <f/> child nodes used by some Excel versions.
function xlsx(n,{fixed=false,cache='<v>'+4*n+'</v>',range='B1:C2',last=''}={}){
  const {zipSync,strToU8}=require('fflate');
  const ns='http://schemas.openxmlformats.org/',core=ns+'spreadsheetml/2006/main';
  const doc=ns+'officeDocument/2006/relationships',rel=ns+'package/2006/relationships';
  const links=(type,target)=>strToU8('<Relationships xmlns="'+rel+'"><Relationship Id="rId1" Type="'+doc+'/'+type+'" Target="'+target+'"/></Relationships>');
  return zipSync({
    '[Content_Types].xml':strToU8('<Types xmlns="'+ns+'package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'),
    '_rels/.rels':links('officeDocument','xl/workbook.xml'),
    'xl/_rels/workbook.xml.rels':links('worksheet','worksheets/sheet1.xml'),
    'xl/workbook.xml':strToU8('<workbook xmlns="'+core+'" xmlns:r="'+doc+'"><sheets><sheet name="Plan" sheetId="1" r:id="rId1"/></sheets></workbook>'),
    'xl/worksheets/sheet1.xml':strToU8('<worksheet xmlns="'+core+'"><sheetData><row r="1"><c r="A1"><v>'+n+'</v></c>'+
      '<c r="B1"'+(fixed?'':' cm="1"')+'><f t="array" ref="'+range+'">A1*{1,2;3,4}</f><v>'+n+'</v></c>'+
      '<c r="C1"><v>'+2*n+'</v></c></row><row r="2"><c r="B2"><f/><v>'+3*n+'</v></c>'+
      '<c r="C2">'+cache+'</c>'+last+'</row></sheetData></worksheet>')
  });
}
function pair(before,after){
  return create().openWorkbook(after,'xlsx','Later',{formulas:true},now,{kind:'xlsx',source:before,name:'Earlier'});
}
test('Saved result checks distinguish cached children from formulas and never use their values for calculation',()=>{
  for(const fixed of [false,true]){
    const left=xlsx(3,{fixed}),right=xlsx(5,{fixed});
    const exact=pair(left,right);
    const expected={formulas:4,matched:4,close:0,different:0,unavailable:0};
    const strict={requireSaved:true};
    const map=compare(exact,'B1:C2',strict);
    assert.deepEqual(map.savedResults,{earlier:expected,current:expected});
    assert.deepEqual([map.results,map.inputs,map.formulas,map.numeric],[4,0,0,4]);
    assert.deepEqual(explain(exact,'C2',strict).savedResults,{earlier:'matched',current:'matched'});
    assert.equal(restore(exact,'C2',strict).search.result,12);
    for(const [cache,status] of [['<v>12.000000001</v>','close'],['<v>987654</v>','different'],['','unavailable']]){
      const altered=xlsx(3,{fixed,cache});
      for(const [a,b,side] of [[altered,right,'earlier'],[right,altered,'current']]){
        const r=pair(a,b),result=explain(r,'C2');
        assert.equal(result[side],12);
        assert.equal(result.savedResults[side],status);
        assert.throws(()=>explain(r,'C2',strict),/saved result/);
        assert.throws(()=>restore(r,'C2',strict),/saved result/);
        assert.throws(()=>compare(r,'B1:C2',{...strict,limit:1,offset:8,tolerance:1000}),/saved result/);
        const report=compare(r,'B1:C2',{limit:1,show:'formulas'});
        assert.deepEqual(report.savedResults[side],{...expected,matched:3,[status]:1});
        assert.doesNotMatch(JSON.stringify([result,report]),/987654|12\.000000001|A1\*/);
        assert.equal(explain(r,'B1',strict).savedResults[side],'matched');
      }
    }
  }
});
test('A stored output needs a unique coordinate and the same owner and dimensions after recalculation',()=>{
  const correct=xlsx(3);
  for(const settings of [{last:'<c r="C2"><v>12</v></c>'},{range:'B1:C3'}]){
    const r=pair(correct,xlsx(3,settings));
    const report=explain(r,'C2');
    assert.deepEqual([report.earlier,report.current,report.savedResults.earlier,report.savedResults.current],[12,12,'matched','unavailable']);
    assert.throws(()=>compare(r,'B1:C2',{requireSaved:true}),/saved result/);
  }
});

test('A changed array mode is one opt-in revision and follows the formula on both sets of private trials',()=>{
  const a=single('2',{arrayTargets:{B1:[0,0]}}),b=single('6');
  const r=open(a,b),grant={includeFormula:true};
  assert.throws(()=>explain(r,'B1'),/formula changed/);
  const result=explain(r,'B1',grant);
  assert.deepEqual(result.items.map(v=>[v.address,v.effect]),[['Plan!B1',4],['Plan!A1',4]]);
  assert.deepEqual(result.trials.map(v=>[v.result,v.earlierResult]),[[3,3],[7,7],[7,7],[11,11]]);
  assert.deepEqual([result.items[0].earlierMode,result.items[0].currentMode],['implicit','fixed']);
  assert.equal(restore(r,'B1',grant).search.status,'unreachable');
  const fix=restore(r,'B1',{...grant,goal:7});
  assert.deepEqual(fix.proposal.edits,[{address:'Plan!A1',from:6,to:2}]);
  assert.equal(fix.search.revisedFormula,'Plan!B1');
  assert.deepEqual(explain(r,'B1',grant),result);
  assert.deepEqual(explain(open(b,a),'B1',grant).items.map(v=>v.effect),[-4,-4]);
  const plain=explain(r,'B1',{...grant,includeValues:false});
  assert.doesNotMatch(JSON.stringify(plain),/SUM|IF|implicit|fixed|effect|result":/);
  assert.equal(plain.revisedFormula,'Plan!B1');
  const other=single('2',{arrayTargets:{B1:[0,0]}});
  other[0].rows[0][1]='=SUM(IF(A1:A3>1,A1:A3,0))';
  const two=explain(open(other,b),'B1',grant);
  assert.deepEqual(two.trials,result.trials);
  assert.equal(two.revisedFormula,'Plan!B1');
});
test('Two changed modes are two revisions. A changing singleton is not an implicit authorization',()=>{
  const v=(n,fixed)=>[sheet([[n,'=SUM(A1:A2)','=SUM(A1:A2)','=B1+C1'],['3']],
    {arrayTargets:{B1:fixed?[1,1]:[0,0],C1:fixed?[1,1]:[0,0]}})];
  assert.throws(()=>explain(open(v('1',true),v('2',false)),'D1',{includeFormula:true}),/More than one formula/);
  const u=n=>[sheet([[n,'=IF(A1=1,SEQUENCE(1),1)']])];
  const r=open(u('1'),u('2'));
  assert.throws(()=>explain(r,'B1',{includeFormula:true}),/arrays or spills/);
});
