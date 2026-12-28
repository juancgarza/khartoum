'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),{resolve}=require('node:path');
const create=require('../dist/workbook.cjs');
const {open}=require('../api.cjs');
const batch=require('../../web/agent-batch.js');
const source=name=>resolve(__dirname,'../../examples/'+name+'.xlsx');
const job=args=>({format:'khartoum.recipe/v1',steps:[{tool:'check_refresh',args}]});
const sheet=(name,rows,rest)=>({name,rows,styles:{},...rest});
function example(){
  const left=sheet('Sales',[['Ticket','Amount'],['North','3'],['South','2']]);
  const right=sheet('Payout',[['Ticket','Amount'],['North','3'],['South','2']],{
    query:{source:'transform',width:2,height:3,plan:{source:{kind:'connection',name:'Book'},steps:[]}}
  });
  return {name:'Run',index:0,sheets:[left,right],transforms:[
    {name:'Book',plan:{source:{kind:'range',ref:'Sales!$A$1:$B$3'},steps:[]}}
  ]};
}
function reader(workbook,grant={}){
  return create().openWorkbook(Buffer.from(JSON.stringify(workbook)),'khartoum','Run',grant,46383.25);
}
const target={sheet:'Payout'};
test('Count all result positions, page exceptions and keep query contents out of the answer',()=>{
  const w=example();
  w.sheets[0].rows[0][1]='Private heading';
  w.sheets[0].rows[1][0]='Confidential';
  w.sheets[0].rows[1][1]='3.0001';
  w.sheets[0].rows[2][1]="'2";
  const s=reader(w,{tools:['check_refresh']});
  const run=(offset,tolerance=0)=>s.call('check_refresh',{...target,offset,limit:2,tolerance});
  const first=run(0),second=run(first.next);
  assert.deepEqual([first.checked,first.passed,first.failed,first.affected,first.total,second.next],[6,2,4,2,4,null]);
  assert.deepEqual([...first.items,...second.items].map(x=>[x.address,x.kind]),[
    ['Payout!B1','header'],['Payout!A2','value'],['Payout!B2','value'],['Payout!B3','type']
  ]);
  assert.equal(run(0,0.001).failed,3);
  assert.doesNotMatch(JSON.stringify([first,second]),/Confidential|Private|Sales|Amount|3\.0001/);
  assert.throws(()=>s.call('read_range',{range:'Payout!A2'}),/unavailable/);
  for(const args of [{},{...target,table:'Wrong'},{...target,path:'tmp'},{...target,tolerance:-1},{...target,offset:0.2}]){
    assert.throws(()=>s.call('check_refresh',args));
  }
  assert.throws(()=>s.recipes.validate(job({})),/linked/);
});
test('Rows, errors, nulls and generated series are checked without loading an output',()=>{
  const w=example(),check=()=>reader(w).call('check_refresh',target);
  const grant=w.transforms[0].plan;
  assert.equal(check().ok,true);
  w.sheets[0].rows.push(['Back','7']);grant.source.ref='Sales!A1:B4';
  assert.deepEqual(check().items,[{address:'Payout!A4',kind:'added'},{address:'Payout!B4',kind:'added'}]);
  grant.source.ref='Sales!A1:B2';
  assert.deepEqual(check().items.map(r=>r.kind),['removed','removed']);
  grant.source.ref='Sales!A1:B3';
  w.sheets[0].rows[1][0]="'";w.sheets[1].rows[1][0]='';
  w.sheets[0].rows[2][1]='=1/0';w.sheets[1].rows[2][1]='=1/0';
  assert.deepEqual(check().items.map(r=>r.kind),['type','error']);
  assert.equal(check().errors,1);
  grant.source={kind:'series',series:'numbers',name:'Ticket',start:10,delta:2,count:4};
  const result=check();
  assert.deepEqual([result.refreshedRows,result.refreshedColumns,result.checked,result.failed],[4,1,8,7]);
});
test('Independent proposal checks detect stale linked results on the trial model alone',()=>{
  const w=example(),s=reader(w),watch=['Sales!B3'];
  const plan=s.call('preview_inputs',{edits:[{address:'Sales!B3',value:9}],watch}).proposal;
  const steps=job(target),review=s.checkPlan(plan,steps);
  assert.deepEqual([review.before.checks.failed,review.after.checks.failed],[0,1]);
  assert.deepEqual(review.after.steps[0].result.items,[{address:'Payout!B3',kind:'value'}]);
  assert.equal(s.call('check_refresh',target).ok,true);
  const summary=batch.proposal(review,true);
  assert.equal(summary.steps[0].after.issues[0].kind,'value');
  assert.equal(s.call('read_range',{range:'Payout!B3'}).cells[0].value,2);
});
test('Grants cover both sides, every dependency and even added rows',()=>{
  const deny=(w,grant={})=>assert.throws(()=>reader(w,grant).call('check_refresh',target),
    e=>!e.message.includes('Secret')&&/visible|granted|Grant|Use workbook|dependenc|automatic|calculation/i.test(e.message));
  deny(example(),{sheets:['Payout']});deny(example(),{sheets:['Sales']});
  for(const i of [0,1]){
    for(const config of [{hiddenRows:[0]},{hiddenRows:[2]},{hiddenCols:[1]},
      {outline:{rows:[[1,2,1,true]]}},{protection:{sheet:true},styles:{B2:{hideFormula:true}}}]){
      const w=example();Object.assign(w.sheets[i],config);deny(w);
    }
  }
  const growing=example();
  growing.transforms[0].plan.source.ref='Sales!A1:B4';
  growing.sheets[1].hiddenRows=[3];deny(growing);
  for(const source of [{kind:'file',name:'Secret',frame:{columns:['ID'],cells:['sSecret']}},
    {kind:'local',sql:"SELECT 'Secret'"},{kind:'sheets',sql:'SELECT 1'},{kind:'connection',name:'Book'}]){
    const w=example();w.transforms[0].plan.source=source;deny(w);
    if(source.kind!=='connection'){
      const joined=example();joined.transforms[0].plan.steps=[{op:'append',other:source}];deny(joined);
    }
  }
});
test('Native Power Query tables in the example gallery work in the standalone reader',()=>{
  for(const [title,table,count] of [['House-Close','Receipts',66],['Matinee','OpeningWeek',40]]){
    const all=open(source(title),{tools:['check_refresh']});
    const command=job({table}),data=batch.replay(all,command);
    assert.deepEqual(data.checks,{checked:count,passed:count,failed:0,ok:true});
    assert.equal(all.verify(command,data).identical,true);
    const scoped=open(source(title),{tools:['check_refresh'],sheets:[title==='Matinee'?'Daily':'Receipts']});
    assert.throws(()=>scoped.call('check_refresh',{table}));
  }
});

test('CLI uses a deterministic recipe with per-file pass status and a nonzero code on drift',{timeout:45000},t=>{
  const {spawnSync}=require('node:child_process');
  const dir=fs.mkdtempSync(resolve(require('node:os').tmpdir(),'kh-refresh-'));
  t.after(()=>fs.rmSync(dir,{recursive:true,force:true}));
  const file=name=>resolve(dir,name);
  const first=example(),second=example();
  second.sheets[0].rows[1][1]='9';
  const run=(...args)=>{
    const r=spawnSync(process.execPath,[resolve(__dirname,'../dist/khartoum.cjs'),'--tools','check_refresh',...args],
      {encoding:'utf8',timeout:30000});
    if(r.error)throw r.error;
    return {status:r.status,output:r.stdout?JSON.parse(r.stdout):{},errors:r.stderr};
  };
  const a=file('A.khartoum'),b=file('B.khartoum'),recipe=file('test.khrecipe.json');
  fs.writeFileSync(a,JSON.stringify(first));fs.writeFileSync(b,JSON.stringify(second));
  const table=run('--require-pass',source('Matinee'),'check_refresh','OpeningWeek');
  assert.equal(table.status,0,table.errors);assert.equal(table.output.checked,40);
  const r=run('--require-pass','--verify','--recipe-out',recipe,a,'check_refresh',JSON.stringify(target));
  assert.equal(r.status,0,r.errors);assert.equal(r.output.verification.identical,true);
  assert.deepEqual(JSON.parse(fs.readFileSync(recipe)),job(target));
  const changed=run('--require-pass',b,'run',recipe);
  assert.equal(changed.status,2);assert.equal(changed.output.checks.failed,1);
  const result=run('--require-pass','--verify','--details','batch',recipe,a,b);
  assert.equal(result.status,2,result.errors);
  assert.deepEqual([result.output.totals.verified,result.output.totals.checked,result.output.totals.failed],[2,12,1]);
  assert.deepEqual(result.output.files[1].steps[0].issues,[{address:'Payout!B2',kind:'value'}]);
  assert.deepEqual(JSON.parse(fs.readFileSync(b)),second);
});
