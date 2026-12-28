'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const {resolve}=require('node:path'),fs=require('node:fs'),create=require('../dist/workbook.cjs');
const {zipSync,unzipSync,strFromU8,strToU8}=require('fflate');
const now=46383.25,tool='trace_issues',grant={formulas:true,tools:[tool]};
const sheet=(name,rows,extra={})=>({name,rows,styles:{},...extra});
const open=(sheets,access=grant)=>create().openWorkbook(Buffer.from(JSON.stringify({name:'Review',index:sheets.findIndex(s=>!s.hidden),sheets})),'khartoum','Review',access,now);
const call=(sheets,args={},access=grant)=>open(sheets,access).call(tool,args);
const example=name=>fs.readFileSync(resolve(__dirname,'../../examples/'+name+'.xlsx'));
function schedule(){
  return [sheet('Seats',[['Screen','Sold','Unit'],['CONFIDENTIAL','0','=981723/B2'],['Night','0','=981723/B3']]),
    sheet('Totals',[['=Seats!C2+1','=Seats!C3+1','=SUM(A1:B1)','=IF(FALSE,A1,1/0)','=C1+D1']])];
}
const tallies=r=>[r.issues,r.starts,r.groups,r.shared,r.links,r.cycles];
test('Observed problems group relative copies and count a shared result once',()=>{
  const r=open(schedule()),first=r.call(tool,{limit:1});
  assert.equal(first.untrustedData,true);
  assert.deepEqual(tallies(first),[7,3,2,2,6,0]);
  assert.equal(first.total,2);assert.equal(first.next,1);
  assert.deepEqual(first.items[0],{address:'Seats!C2',kind:'#DIV/0!',count:5,starts:2,shared:1,hops:2,
    path:['Seats!C2','Totals!A1','Totals!C1']});
  const last=r.call(tool,{offset:1});
  assert.equal(last.next,null);
  assert.equal(last.items[0].address,'Totals!D1');assert.equal(last.items[0].count,2);
  assert.equal(last.items[0].fn,'IF');
  const group=r.call(tool,{start:'Totals!C1'});
  assert.equal(group.start.address,'Seats!C2');
  assert.deepEqual(group.items.map(i=>i.address),['Seats!C2','Seats!C3','Totals!A1','Totals!B1','Totals!C1']);
  assert.deepEqual(group.items.map(i=>i.shared),[false,false,false,false,true]);
  const paths=r.call(tool,{address:'Totals!E1'});
  assert.equal(paths.total,3);
  assert.deepEqual(paths.items.map(i=>i.path),[
    ['Seats!C2','Totals!A1','Totals!C1','Totals!E1'],
    ['Seats!C3','Totals!B1','Totals!C1','Totals!E1'],
    ['Totals!D1','Totals!E1']]);
  assert.equal(r.call(tool,{address:'Totals!D1'}).total,1); // IF does not read A1
  assert.doesNotMatch(JSON.stringify([first,last,group,paths]),/981723|CONFIDENTIAL|Night|FALSE|Seats!B[23]|\/B[23]/);
  assert.deepEqual(first,r.call(tool,{limit:1}));
});
test('Table-free questions select one sheet and cannot acquire formula access',()=>{
  const r=open(schedule(),{...grant,sheets:['Totals']});
  for(const q of ['Group errors','Trace errors','¿Dónde empiezan los errores?']){
    assert.deepEqual(r.planQuestion('Totals!B1:E3',q),{tool,args:{sheet:'Totals'}});
  }
  for(const q of ['Why is C1 an error?','Trace error in C1','¿De dónde viene el error en C1?']){
    const {args}=r.planQuestion('Totals!A1',q);
    assert.deepEqual(args,{sheet:'Totals',address:'Totals!C1'});
    assert.equal(r.call(tool,args).total,2);
  }
  for(const q of ['Why does C1 differ from Excel?','¿Por qué C1 no coincide con Excel?']){
    assert.deepEqual(r.planQuestion('Totals!A1',q),{tool,args:{sheet:'Totals',address:'Totals!C1',basis:'saved'}});
  }
  assert.throws(()=>r.planQuestion('Totals!A1','Trace error in Seats!C2'),/selected sheet/);
  assert.throws(()=>open(schedule(),{}).planQuestion('Totals!A1','Group errors'),/trace_issues/);
});
test('Grants, hidden ranges and filters cut paths without naming excluded sheets or cells',()=>{
  const permitted=open(schedule(),{...grant,sheets:['Totals']});
  const short=permitted.call(tool);
  assert.equal(short.partial,true);
  assert.equal(short.issues,5);
  assert.doesNotMatch(JSON.stringify(short),/Seats|981723|CONFIDENTIAL/);
  assert.deepEqual(short,call(schedule(),{sheet:'Totals'}));
  assert.throws(()=>permitted.call(tool,{sheet:'Seats'}),/visible/);
  assert.throws(()=>permitted.call(tool,{address:'Seats!C2'}),/visible/);
  assert.throws(()=>call(schedule(),{sheet:'Totals',start:'Seats!C2'}),/visible issue/);
  for(const opts of [{hiddenRows:[1]},{filters:[{x:0,include:['Night']}]},{protection:{sheet:true},styles:{C2:{hideFormula:true}}}]){
    const sheets=schedule();Object.assign(sheets[0],opts);
    const r=call(sheets);
    assert.equal(r.issues,6);assert.equal(r.partial,true);
    assert.doesNotMatch(JSON.stringify(r),/Seats!C2|981723/);
    assert.throws(()=>call(sheets,{address:'Seats!C2'}),/visible/);
  }
  const hidden=schedule();hidden[0].hidden=true;
  assert.deepEqual(call(hidden),short);
  const s=[sheet('Closed',[['=1/0'],[],['=1/0']],{hiddenRows:[1]}),sheet('Open',[['=SUM(Closed!A1:A3)']])];
  const result=call(s,{address:'Open!A1'});
  assert.equal(result.partial,true);assert.equal(result.links,0);assert.deepEqual(result.items[0].path,['Open!A1']);
});
test('Arrays, volatile neighbors, long paths, dynamic reads and disjoint loops',()=>{
  for(const extra of [{},{arrayTargets:{A1:[2,1]}}]){
    const rows=[['=SEQUENCE(1,2)/0','','=B1','=TODAY()','=INDIRECT("C1")']];
    const data=call([sheet('Show',rows,extra)],{address:'Show!E1'});
    assert.equal(data.issues,4);
    assert.deepEqual(data.items[0].path,['Show!A1','Show!B1','Show!C1','Show!E1']);
    for(const options of [{hiddenCols:[0]},{hiddenCols:[1]}]){
      const result=call([sheet('Show',rows,{...extra,...options})]);
      assert.equal(result.partial,true);
      assert.doesNotMatch(JSON.stringify(result),/Show![AB]1/);
      assert.throws(()=>call([sheet('Show',rows,{...extra,...options})],{requireClean:true}),/cannot be inspected/);
    }
  }
  const cycle=call([sheet('Loop',[['=B1','=A1','=A1*2','=D1']])]);
  assert.deepEqual(tallies(cycle),[4,2,2,0,4,2]);assert.deepEqual(cycle.items.map(s=>s.loop),['Loop!A1','Loop!D1']);
  const chain=Array.from({length:20},(_,i)=>[i?'=A'+i:'=1/0']);
  const path=call([sheet('Path',chain)],{address:'Path!A20'}).items[0];
  assert.equal(path.hops,19);assert.equal(path.clipped,true);assert.equal(path.path.length,8);
  assert.deepEqual([path.path[0],path.path.at(-1)],['Path!A1','Path!A20']);
});
test('Sparse full columns intersect only issues in the column and recheck hidden positions',()=>{
  const inputs=[[1,0,'=1/0'],[1,1048575,'=1/0'],...Array.from({length:50},(_,j)=>[9,j+4,'=NA()'])];
  const sheets=[{name:'Input',styles:{},cells:inputs},sheet('Check',[['=SUM(Input!B:B)']])];
  const r=call(sheets,{address:'Check!A1'});
  assert.deepEqual(r.items.map(item=>item.address),['Input!B1','Input!B1048576']);
  assert.equal(r.links,2);
  sheets[0].hiddenRows=[10000];
  const blocked=call(sheets,{address:'Check!A1'});
  assert.equal(blocked.partial,true);assert.equal(blocked.total,1);assert.equal(blocked.links,0);
});
test('Repeated full-column reads use one range, including overlaps and duplicate scalar reads',()=>{
  const src=sheet('Raw',Array.from({length:550},()=>['=1/0']));
  const dest=sheet('Totals',Array.from({length:540},()=>['=SUM(Raw!A:A)']));
  const r=call([src,dest],{address:'Totals!A540',limit:4,offset:546});
  assert.deepEqual(tallies(r),[1090,550,1,540,297000,0]);
  assert.equal(r.total,550);assert.equal(r.partial,false);assert.equal(r.next,null);
  assert.deepEqual(r.items.at(-1).path,['Raw!A550','Totals!A540']);
  const overlap=sheet('Overlap',[['=IFERROR(SUM(Raw!A1:A260),0)+IFERROR(Raw!A8,0)+SUM(Raw!A100:A320)']]);
  const q=call([src,overlap],{address:'Overlap!A1'});
  assert.equal(q.total,320);assert.equal(q.links,320);
});
test('Saved differences retain cache tolerance, typed issues and the original reporting clock',()=>{
  const file='xl/worksheets/sheet1.xml',files=unzipSync(example('Encore-Earlier'));
  const original=strFromU8(files[file]);
  const session=bytes=>create().openWorkbook(bytes,'xlsx','Read',grant,now);
  const read=args=>session(zipSync(files)).call(tool,{basis:'saved',...args});
  const good=read({requireClean:true});
  assert.equal(good.ok,true);assert.equal(good.issues,0);assert(good.checked>0);
  files[file]=strToU8(original.replace('<v>1200</v>','<v>1200.00000003</v>'));
  assert.equal(read().issues,0);
  files[file]=strToU8(original.replace('<v>1200</v>','<v>398657</v>').replace('<v>1500</v>','<v>876543</v>'));
  const differences=read({address:'Settlement!E5'});
  assert.equal(differences.issues,2);assert.equal(differences.groups,1);
  assert.deepEqual(differences.items[0].path,['Settlement!A5','Settlement!E5']);
  assert.equal(read({requireClean:true}).ok,false);
  assert.doesNotMatch(JSON.stringify(differences),/398657|876543|1200|1500|Seats|Inputs/);
  const archive=example('Encore-Archive');
  const checked=session(archive).call(tool,{basis:'saved'});
  assert(checked.items.some(r=>r.clock));assert(checked.items.some(r=>r.calendar));
  const pinned=create().openWorkbook(archive,'xlsx','Read',grant,Date.UTC(2021,2,1,12)/86400000+25569);
  assert.equal(pinned.call(tool,{basis:'saved',requireClean:true}).ok,true);
});
test('A clean trace can check a proposed edit twice without committing it or accepting a partial fix',()=>{
  const s=open(schedule(),{...grant,tools:[tool,'preview_inputs']});
  const job={format:s.recipes.format,steps:[{tool,args:{sheet:'Seats',requireClean:true}}]};
  function proposal(n){
    const edits=Array.from({length:n},(_,k)=>({address:'Seats!B'+(k+2),value:5}));
    return s.call('preview_inputs',{edits,watch:['Totals!C1']}).proposal;
  }
  const before=s.call(tool);
  const one=s.checkPlan(proposal(1),job),both=s.checkPlan(proposal(2),job);
  assert.equal(one.before.checks.failed,2);assert.equal(one.after.checks.failed,1);
  assert.equal(both.after.checks.ok,true);assert.equal(both.after.steps[0].result.groups,0);
  assert.deepEqual(s.call(tool),before);
  assert.throws(()=>s.checkPlan(proposal(1),{...job,steps:[{tool,args:{}}]}),/observation/);
  const {proposal:summary}=require('../../web/agent-batch.js');
  const report=summary(one,false);
  assert.equal(report.steps[0].before.trace.issues,2);assert.equal(report.steps[0].after.trace.issues,1);
  assert.doesNotMatch(JSON.stringify(report),/Seats|Totals|981723|DIV/);
});
test('Narrow input schema, approval defaults and invalid checks',()=>{
  const s=open(schedule()),empty=[sheet('Empty',[[]])];
  assert.deepEqual(s.tools().map(t=>t.name),[tool]);
  assert.throws(()=>open(schedule(),{tools:[tool]}),/formula access/);
  assert.throws(()=>open(schedule(),{}).call(tool),/unavailable/);
  assert.throws(()=>s.call(tool,{basis:'saved'}),/original Excel/);
  assert.throws(()=>s.call(tool,{address:'Seats!A1'}),/visible issue/);
  assert.throws(()=>call(empty,{requireClean:true}),/No visible/);
  for(const args of [{basis:'all'},{limit:33},{offset:-1},{address:'A1',start:'B1'},{requireClean:true,address:'Seats!C2'},
    {start:'Seats!C2',requireClean:true},{input:'A1'},{formula:'=NA()'},{includeValues:true},{grant:true}]){
    assert.throws(()=>s.call(tool,args));
    assert.throws(()=>s.recipes.validate({format:s.recipes.format,steps:[{tool,args}]}));
  }
});

test('Only requested, editable numeric inputs read individually by multiple starting cells are returned',()=>{
  const rows=[['637821','0','=A1/B1','=A1/B1','=SUM(A1:B1)/0','=IF(FALSE,B1,1/0)']];
  const run=extra=>open([sheet('Desk',rows,extra)]);
  const s=run();
  assert(!Object.hasOwn(s.call(tool),'inputs'));
  const report=s.call(tool,{includeInputs:true});
  assert.deepEqual(report.inputs,[{address:'Desk!A1',starts:2},{address:'Desk!B1',starts:2}]);
  assert.doesNotMatch(JSON.stringify(report),/637821|FALSE|A1\/B1/);
  for(const extra of [{hiddenCols:[0]},{styles:{A1:{numFmt:';;;'}}},
    {rules:[{range:[0,0,0,0],rule:{type:'Formula',formula:'1=1',format:{numFmt:';;;'}}}]}]){
    assert.deepEqual(run(extra).call(tool,{includeInputs:true}).inputs,[{address:'Desk!B1',starts:2}]);
  }
  assert.deepEqual(run({protection:{sheet:true}}).call(tool,{includeInputs:true}).inputs,[]);
  for(const args of [{address:'Desk!C1'},{start:'Desk!D1'},{requireClean:true}]){
    assert.throws(()=>s.call(tool,{includeInputs:true,...args}),/shared inputs/);
  }
});

test('Reused reader traces match fresh sessions across views, targets and worksheet scopes',()=>{
  const s=open(schedule());
  const calls=[
    {},{limit:1,offset:1},{start:'Totals!C1'},{address:'Totals!E1'},{start:'Seats!C3'},
    {address:'Totals!C1'},{limit:2},{sheet:'Totals',address:'Totals!C1'},{address:'Totals!E1'},
    {sheet:'Seats'},{requireClean:true},{sheet:'Seats',includeInputs:true},{start:'Totals!D1'},
    {sheet:'Totals',requireClean:true},{address:'Seats!C2'},{address:'Totals!E1'}
  ];
  for(const args of calls){
    const expected=open(schedule()).call(tool,args),actual=s.call(tool,args);
    assert.deepEqual(actual,expected);
    actual.items[0].address='FORGED';actual.items[0].path.splice(0);actual.items.length=0;
    assert.deepEqual(s.call(tool,args),expected);
  }
  const data=example('Intermission');
  const read=()=>create().openWorkbook(data,'xlsx','Read',grant,now);
  const r=read();
  const plan=JSON.parse(fs.readFileSync(resolve(__dirname,'../../examples/Intermission.khplan.json')));
  for(const args of [{includeInputs:true},{basis:'saved'},{basis:'errors',address:plan.watch[0].address},
    {sheet:'Shows'},{basis:'saved',requireClean:true},{sheet:'Statement'},{includeInputs:true}]){
    assert.deepEqual(r.call(tool,args),read().call(tool,args));
  }
});
