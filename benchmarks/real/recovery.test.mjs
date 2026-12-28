import assert from 'node:assert/strict';
import {test} from 'node:test';
import {spawnSync} from 'node:child_process';
import {fileURLToPath} from 'node:url';
import {fields,aggregate} from './recovery-score.mjs';
import {questions,summary,verifyTrials} from './recovery-proof.mjs';

test('Freeze the first eligible input, including a negative decimal, and change only its stored XML value',()=>{
  const script=String.raw`
from recovery_cases import select_input,zero,refs
xml=b"""<worksheet><sheetData><row r="1">
  <c r="C1"><v>8</v></c><c r="A1"><v>-1.25</v></c>
  <c r="E1"><f>$A1*C$1</f><v>-10</v></c>
  <c r="D1"><f>C1/$A$1</f><v>-6.4</v></c>
  <c r="F1"><f>A1</f><v>-1.25</v></c>
</row></sheetData></worksheet>"""
assert select_input(xml)==(0,[3,4])
changed,v=zero(xml,0)
assert v==-1.25 and changed==xml.replace(b'>-1.25<',b'>0<',1)
for bad in ['Other!A1','A1:B5','"A1"+C1','SUM(A1)','Q[Field]','LOG10(A1)']:
    assert not refs(bad)
assert refs('-1.5E-3*A1+$C$2')=={'A1','C2'}
assert select_input(xml.replace(b'<row ',b'<row hidden="1" ')) is None
assert select_input(xml.replace(b'<sheetData>',b'<sheetProtection/><sheetData>')) is None
assert select_input(xml.replace(b'<v>-1.25<',b'<v>0<',1))==(2,[3,4])
`;
  const r=spawnSync('python3',['-B','-c',script],{cwd:fileURLToPath(new URL('.',import.meta.url))});
  assert.equal(r.status,0,r.stderr.toString());
});
test('Question and decoys use pinned numbers independently of the calculated result or exposed address',()=>{
  const q={tab:0,cell:0,outputs:[1,2]},t={names:["O'Brien"],cells:[[0,1,1,'200'],[0,2,1,'-2.5'],[1,1,1,'20']]};
  const a=questions(q,t,-16,0);
  assert(a.hit("'O''Brien'!A1"));assert(!a.hit("'Another'!A1"));
  assert.deepEqual(a.values,[-8,-16,-24]);
  assert.deepEqual(questions(q,t,-16,1).values,[-16,-24,-8]);
  assert.deepEqual(questions(q,t,-16,2).values,[-24,-8,-16]);
  assert.equal(a.checks[0].expected,200);assert.equal(a.checks[1].expected,-2.5);
  assert.equal(a.checks[0].address,"'O''Brien'!B1");assert.equal(a.checks[0].tolerance,200*1e-9);
  assert.throws(()=>questions(q,t,0,0));assert.throws(()=>questions(q,{...t,cells:t.cells.slice(1)},5,0));
});
test('Investigate gets no target, and a disagreement with the direct reads invalidates the receipt',()=>{
  const saved={checked:3,matched:1,held:0,unavailable:0},errors={issues:0},links={files:0,total:0};
  const differences={issues:2,inputs:[{address:'A!A1',starts:2}]};
  const session={call(name,args){
    if(name==='investigate'){
      assert.deepEqual(args,{});
      const trail=Object.entries({errors,links,excel:saved,differences}).map(([action,result])=>({action,result}));
      return {trail,original:true,steps:trail.length};
    }
    return {error_cells:{total:0},check_links:links,check_excel:saved,trace_issues:differences}[name];
  }};
  assert.equal(summary(session).input.length,1);
  errors.issues=1;assert.throws(()=>summary(session));
});
test('Neither a match on checkpoints alone nor an invented candidate is evidence for a proposal',()=>{
  const session={call:()=>({proposal:{}}),checkPlan:()=>({after:{steps:[
    {result:{issues:0}},{result:{issues:1}},{result:{passed:2}}],checks:{ok:false}}})};
  const result={proposal:null,checks:null,search:{input:'A!A1',basis:'saved',matches:0,status:'unresolved',
    rows:[1,2].map(value=>({value,status:'different',remaining:0,different:1,passed:2}))}};
  const check=()=>verifyTrials(session,'A!A1',[{address:'A!B1'},{address:'A!C1'}],[1,2],result);
  assert.equal(check(),null);
  result.search.rows[0].status='match';assert.throws(check);
  result.search.rows[0].status='different';result.search.rows[0].value=11;assert.throws(check);
});
test('All books count, including wrong proposals, existing defects, abstentions and false positive controls',()=>{
  const row=(index,more)=>({index,...Object.fromEntries(fields.map(k=>[k,0])),...more});
  const found={alteredDifferences:1,silent:1,offered:1,found:1,first:1,tested:1,control:1};
  const good=row(0,{...found,clean:1,exact:1,silentExact:1,checks:5});
  const rows=[good,row(1,{...found,originalDifferences:1,wrong:1,checks:8,controlProposal:1}),
    row(2,{...found,ambiguous:1}),row(3,{clean:1})];
  const a=aggregate(rows);
  assert.deepEqual([a.books,a.offered,a.wrong,a.exact,a.checks,a.controlProposal],[4,3,1,1,13,1]);
  for(const extra of [{first:0},{wrong:1},{control:0},{controlProposal:2},{checks:0},{address:'private'},
    {silentExact:0},{chainExact:1},{calendar:1},{alteredErrors:1},{originalErrors:1},{tested:2},{first:-1}])assert.throws(()=>aggregate([{...good,...extra}]));
});
