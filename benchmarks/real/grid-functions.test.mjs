// No fixture contents needed. The public index must account for every case
// once and must never turn user labels or formulas into function names.
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {addCase,orderedGroups,verifyGroups,remaining} from './grid-functions.mjs';

const functions=Object.create({PRIVATE:true});
for(const k of ['SUM','FILTER','T.DIST.2T','XLOOKUP','@SECRET','BAD NAME'])functions[k]=true;
const catalogue={functions};
function sample(){
  const groups=new Map();
  const add=(names,status,extra={})=>addCase(groups,catalogue,names,{status,parity:status!=='skip',...extra});
  add(['SUM','FILTER'],'pass');
  add(['SUM','SUM'],'fail',{failKind:'wrong-value'});
  add(['FILTER'],'fail',{failKind:'wrong-spill-size'});
  add(['T.DIST.2T'],'unsupported');
  add(['XLOOKUP'],'error');
  add([],'pass');
  add(['PRIVATE','SUM'],'skip',{skipReason:'volatile'});
  add(['@SECRET'],'skip',{skipReason:'environment'});
  add(['BAD NAME'],'pass');
  add(['BOOKLABEL'],'pass');
  return {
    byFunction:orderedGroups(groups),
    total:{cases:10,pass:4,fail:2,unsupported:1,error:1,skip:2,counted:8},
    differences:{'wrong-value':1,'wrong-spill-size':1},
    exclusions:{volatile:1,environment:1}
  };
}

test('only the first listed function owns a case and a spill counts once',()=>{
  const report=sample();
  verifyGroups(report);
  const rows=new Map(report.byFunction.map(r=>[r.name,r]));
  assert.deepEqual([...rows.keys()],['FILTER',...remaining,'SUM','T.DIST.2T','XLOOKUP']);
  assert.deepEqual(rows.get('SUM'),{name:'SUM',cases:2,pass:1,fail:1,unsupported:0,error:0,skip:0,counted:2,
    multiple:2,differences:{'wrong-value':1},exclusions:{}});
  assert.equal(rows.get('FILTER').cases,1);
  assert.equal(rows.get('T.DIST.2T').counted,1);
  assert.equal(rows.get('XLOOKUP').counted,1);
  assert.equal(rows.get(remaining[0]).pass,1);
  assert.equal(rows.get(remaining[1]).cases,4);
  assert.equal(rows.get(remaining[1]).multiple,1);
  assert.equal(rows.get(remaining[1]).counted,2);
  assert.doesNotMatch(JSON.stringify(report),/PRIVATE|SECRET|BAD NAME|BOOKLABEL/);
});

test('refuse unrecognized classifications before reporting',()=>{
  for(const entry of [{status:'fail',failKind:'label'},{status:'skip',skipReason:'__proto__'},{status:'invalid'}]){
    assert.throws(()=>addCase(new Map(),catalogue,['SUM'],entry));
  }
});

test('totals, category counts and all reason counts must reconcile',()=>{
  for(const change of [
    r=>{r.byFunction[0].label='unexpected field'},
    r=>{r.byFunction[0].name='@user-data'},
    r=>{r.byFunction[0].name=r.byFunction[1].name},
    r=>{r.byFunction[0].multiple=2},
    r=>{r.byFunction[0].pass=0.5},
    r=>{r.byFunction[0].counted=2},
    r=>{r.byFunction[0].skip=1},
    r=>{r.byFunction[0].differences={}},
    r=>{r.byFunction[0].differences={other:1}},
    r=>{r.byFunction[2].exclusions={volatile:2}},
    r=>{r.total.pass++},
    r=>{r.exclusions.volatile=0},
    r=>{r.differences['wrong-value']=2},
    r=>{r.byFunction.pop()}
  ]){
    const report=sample();
    change(report);
    assert.throws(()=>verifyGroups(report),assert.AssertionError);
  }
});
