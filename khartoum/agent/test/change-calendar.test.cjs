'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict'),create=require('../dist/workbook.cjs');
const kind='khartoum',now=46383.25,address='Stage!C1',tool='explain_change',preview='preview_restore';
const grant={formulas:true,tools:[tool,preview,'compare_range']},args={address,includeCalendar:true},full={...args,includeValues:true};
function file(a,b,format='date',opts={}){
  const {date1904=false,styles={},formula='=A1+B1',...sheet}=opts;
  return Buffer.from(JSON.stringify({name:'Stage',index:0,date1904,sheets:[
    {name:'Stage',rows:[[a,b,formula]],styles:{C1:{format},...styles},...sheet}
  ]}));
}
function open(before,after,scope=grant){
  return create().openWorkbook(after,kind,'Current',scope,now,{kind,source:before,name:'Earlier'});
}
test('A calendar result is a separate opt-in. The range map and changed calendar inputs remain private',()=>{
  for(const [format,resultType] of [['date','date'],['datetime','date'],['time','time'],['duration','time']]){
    const source=(a,b)=>file(a,b,format,{styles:{A1:{format}}});
    const r=open(source('45600','4'),source('45602','3'));
    for(const q of [tool,preview])assert.throws(()=>r.call(q,{address}),/numeric formula/);
    const map=r.call('compare_range',{range:'Stage!C1',includeValues:true});
    assert.equal(map.numeric,0);
    assert.doesNotMatch(JSON.stringify(map),/4560/);
    const min=r.call(tool,args);
    assert.deepEqual([min.resultType,min.dateSystem,min.unit],[resultType,'1900','days']);
    assert.doesNotMatch(JSON.stringify(min),/4560|trials|effect/);
    const d=r.call(tool,full);
    assert.deepEqual([d.earlier,d.current,d.difference,d.residual,d.canRestore],[45604,45605,1,0,false]);
    assert.deepEqual(d.items.map(x=>x.effect),[2,-1]);
    assert.deepEqual([d.items[0].earlierType,d.items[0].earlier,d.items[0].current],[resultType,null,null]);
    assert.doesNotMatch(JSON.stringify(d),/45600|45602|=A1/);
    assert.throws(()=>r.call(preview,args),/numeric or logical/);
  }
});
test('Exact source fractions survive the 1904 calendar and form matching single-input proposals',()=>{
  const source=a=>file(a,'0','datetime',{date1904:true});
  const r=open(source('0.000000000001'),source('0.25'));
  const d=r.call(tool,full);
  assert.deepEqual([d.dateSystem,d.earlier,d.current],['1904',1e-12,0.25]);
  assert.equal(d.trials[0].earlierResult,1e-12);
  const s=r.call(preview,{...args,calendarGoal:'1904-01-01 00:15:00',relation:'at_most'});
  assert.deepEqual([s.search.status,s.search.unit,s.search.result,s.search.goal,s.search.dateSystem],['proposed','days',1e-12,1/96,'1904']);
  assert.deepEqual(s.inputs,[{address:'Stage!A1',from:0.25,to:1e-12}]);
  assert.deepEqual(s.checks.steps[0].args.checks.at(-1),{address,expected:1e-12});
  assert.equal(r.call(preview,{...args,calendarGoal:'1904-01-01T06:00'}).search.status,'met');
  assert.equal(r.call(preview,{...args,goal:0}).search.status,'unreachable');
  assert.throws(()=>r.call(preview,{...args,calendarGoal:'1903-12-31'}),/YYYY/);
});
test('Excel leap-day serial, whole dates, elapsed hours, tolerances and exact checks use local serial days',()=>{
  const s=open(file('59','1'),file('60','1'));
  const query={...args,calendarGoal:'1900-02-29'};
  const p=s.call(preview,query);
  assert.deepEqual([p.search.goal,p.search.status,p.search.result],[60,'proposed',60]);
  assert.equal(s.call(preview,{...args,calendarGoal:'1900-03-01'}).search.status,'met');
  for(const v of ['1900-01-00','2023-02-29','07/11/2026','2024-01-01T24:00','0000-01-01','2026-12-25 8:00','today','2026-12-28Z'])
    assert.throws(()=>s.call(preview,{...args,calendarGoal:v}),/YYYY/);
  assert.throws(()=>s.call(preview,{...query,goal:60}),/calendarGoal/);
  const t=open(file('1','.25','duration'),file('2','.25','duration'));
  const before=t.call(preview,{...args,calendarGoal:'30:00:00'});
  assert.deepEqual([before.search.status,before.search.goal,before.search.result,before.search.resultType],
    ['proposed',1.25,1.25,'time']);
  assert.equal(t.call(preview,{...args,calendarGoal:'54:00:00.500',tolerance:1/86400}).search.status,'met');
  for(const v of ['1904-02-29','13:60','01:59:62','2.5','1:9','0:00:00Z'])
    assert.throws(()=>t.call(preview,{...args,calendarGoal:v}),/elapsed hours/);
});
test('Reject different epochs, changed result types, unsupported dates, missing caches and hidden branches',()=>{
  const base=file('1','3'),next=file('2','4');
  for(const r of [open(base,file('2','4','date',{date1904:true})),open(file('2','4','time'),file('2','4','time',{date1904:true}))])
    assert.throws(()=>r.call(tool,full),/date system/);
  for(const fmt of ['general','duration'])assert.throws(()=>open(base,file('2','4',fmt)).call(tool,full),/same type/);
  for(const v of ['-4','2958463'])assert.throws(()=>open(base,file(v,'3')).call(tool,full),/valid Excel date/);
  const f=(a,b)=>file(a,b,'date',{formula:'=IF(A1=B1,A1,1/0)'});
  assert.throws(()=>open(f('8','8'),f('9','9')).call(tool,full),/every combination/);
  assert.throws(()=>open(base,file('2','4','date',{hiddenCols:[0]})).call(tool,full),/visible|traceable/);
  assert.throws(()=>open(file('1','3','date',{styles:{C1:{format:'date',numFmt:';;;'}}}),next).call(tool,full),/visible/);
  assert.throws(()=>open(base,next).call(tool,{...full,requireSaved:true}),/exactly matching/);
  assert.throws(()=>open(base,next).call(tool,{address,includeCalendar:1}),/arguments/);
  const r=open(file('1','3','general'),file('2','4','general'));
  assert.deepEqual(r.call(tool,full),r.call(tool,{address,includeValues:true}));
  assert.throws(()=>r.call(preview,{...args,calendarGoal:'2026-12-20'}),/calendarGoal/);
});
test('A changed working-day rule is verified with the two versions and kept current in every proposal',()=>{
  const source=(a,b,formula)=>file(a,b,'date',{formula});
  const r=open(source('45656','1','=WORKDAY(A1,B1)'),source('45656','5','=WORKDAY.INTL(A1,B1,11)'));
  const change=r.call(tool,{...full,includeFormula:true});
  assert.equal(change.revisedFormula,address);
  assert.equal(change.calculations,8);
  assert(change.trials.every(t=>t.result===t.earlierResult));
  const p=r.call(preview,{...args,includeFormula:true,relation:'at_most',goal:45660});
  assert.equal(p.search.status,'proposed');
  assert.deepEqual(p.inputs,[{address:'Stage!B1',from:5,to:1}]);
});
