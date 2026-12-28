'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const {resolve,join}=require('node:path'),{tmpdir}=require('node:os'),fs=require('node:fs');
const {spawnSync}=require('node:child_process'),create=require('../dist/workbook.cjs');
const tool='preview_restore',grant={formulas:true,tools:[tool]},address='Settlement!E5',now=46383.25;
const bytes=(row,extra={})=>Buffer.from(JSON.stringify({name:'X',index:0,sheets:[
  {name:'X',rows:[row],styles:{},...extra}
]}));
const art=name=>resolve(__dirname,'../../examples',name);
const read=name=>fs.readFileSync(art(name));
function open(a,b,allow=grant,kind='khartoum',name='X'){
  return create().openWorkbook(b,kind,name,allow,now,a?{kind,name:'Earlier',source:a}:undefined);
}
function sample(name='Encore',allow=grant){
  return open(read('Encore-Earlier.xlsx'),read(name+'.xlsx'),allow,'xlsx',name);
}
test('The fewest admissible input edits recover a threshold, while reproducing the earlier result takes three edits',()=>{
  const session=sample(),request={address,relation:'at_least',requireSaved:true},row=session.call(tool,request);
  assert.deepEqual(row.proposal,JSON.parse(read('Encore.khplan.json')));
  assert.deepEqual(row.checks,JSON.parse(read('Encore.khrecipe.json')));
  const {search:s}=row;
  assert.deepEqual([s.status,s.earlier,s.current,s.goal,s.result,s.minimum,s.maximum,s.skipped],
    ['proposed',1200,1080,1200,1350,900,1440,0]);
  assert.deepEqual([s.considered,s.qualifying,s.choice],[8,3,6]);
  assert.equal(row.outputs[0].after.value,1350);assert.equal(row.newErrors,0);
  assert.doesNotMatch(JSON.stringify(row),/ROUND|\\.xlsx|NEVER|Ticket price|sample|formatted/);
  const exact=session.call(tool,{address});
  assert.equal(exact.search.result,1200);assert.equal(exact.inputs.length,3);
  const locked=session.call(tool,{...request,allow:['Inputs!$C$5','Inputs!C7']});
  assert.deepEqual([locked.search.status,locked.search.maximum,locked.search.considered],['unreachable',1152,4]);
  assert.equal(locked.proposal,null);assert.equal(locked.checks,null);
  const limited=session.call(tool,{address,maxEdits:2});assert.equal(limited.search.status,'unreachable');
  assert.equal(limited.search.considered,7);
  const meet=session.call(tool,{address,relation:'at_most',goal:1080});
  assert.equal(meet.search.status,'met');assert.equal(meet.proposal,null);
  const lower=session.call(tool,{address,relation:'at_most',goal:915,maxEdits:1});
  assert.equal(lower.search.result,900);assert.equal(lower.inputs[0].address,'Inputs!C5');
  const near=session.call(tool,{address,goal:1153,tolerance:1,maxEdits:1});
  assert.deepEqual(near.inputs,[{address:'Inputs!C7',from:0.25,to:0.2}]);
  assert.equal(near.search.result,1152);
  row.proposal.edits[0].to=0;row.search.allow.pop();
  assert.deepEqual(session.call(tool,request).proposal,JSON.parse(read('Encore.khplan.json')));
  assert.throws(()=>session.recipes.validate({format:session.recipes.format,steps:[{tool,args:request}]}));
});
test('A revised formula can be a factor but never a proposed edit',()=>{
  const s=sample('Encore-Minimum');
  assert.throws(()=>s.call(tool,{address}),/formula changed/i);
  const args={address,includeFormula:true,requireSaved:true};
  const exact=s.call(tool,args);
  assert.equal(exact.search.revisedFormula,'Settlement!C5');
  assert.equal(exact.search.considered,8);
  assert.equal(exact.search.status,'unreachable');
  const threshold=s.call(tool,{...args,relation:'at_least'});
  assert.equal(threshold.search.result,1350);assert.equal(threshold.search.current,1040);
  assert.deepEqual(threshold.inputs,[{address:'Inputs!C6',from:12,to:15}]);
  assert.throws(()=>s.call(tool,{...args,allow:['Settlement!C5']}),/Formulas stay current/);
  assert.doesNotMatch(JSON.stringify(threshold),/MAX|ROUND|\b400\b/);
});
test('Check candidates on fresh copies, skip invalid choices, and never propose introducing visible errors',()=>{
  const pair=(extra={},guard='')=>{
    const source=(a,b)=>bytes([a,b,'=A1+B1',guard],extra);
    return open(source('3','4'),source('0','0'));
  };
  const args={address:'X!C1',relation:'at_least',goal:3};
  const good=pair().call(tool,args);
  assert.deepEqual(good.inputs,[{address:'X!A1',from:0,to:3}]);
  for(const reader of [
    pair({styles:{A1:{choices:['0','1']}}}),
    pair({validations:[{range:[0,0,0,0],kind:'custom',predicate:'A1<2'}]}),
    pair({},'=1/(A1-3)')
  ]){
    const r=reader.call(tool,args);
    assert.deepEqual(r.inputs,[{address:'X!B1',from:0,to:4}]);assert.equal(r.search.skipped,1);
    const no=reader.call(tool,{...args,allow:['X!A1']});
    assert.equal(no.search.status,'blocked');assert.equal(no.search.skipped,1);assert.equal(no.proposal,null);
  }
  const logical=open(bytes(['TRUE','=IF(A1,8,2)']),bytes(['FALSE','=IF(A1,8,2)']));
  assert.deepEqual(logical.call(tool,{address:'X!B1'}).inputs,[{address:'X!A1',from:false,to:true}]);
  const constant=open(bytes(['=3']),bytes(['=3'])).call(tool,{address:'X!A1'});
  assert.equal(constant.search.status,'met');assert.equal(constant.search.considered,1);
});
test('Every path and both files need a grant. Reject file overrides, duplicate input aliases and hidden operands',()=>{
  for(const allow of [{},{formulas:true,tools:['explain_change']},{formulas:true,sheets:['Settlement']}]){
    assert.throws(()=>sample('Encore',allow).call(tool,{address}));
  }
  assert.throws(()=>open(null,bytes(['=5'])),/Attach/);
  assert.throws(()=>open(bytes(['=3']),bytes(['=4']),{tools:[tool]}),/formula/);
  const s=sample();
  for(const extra of [{allow:[]},{allow:['Inputs!C7','inputs!$C$7']},{allow:['Inputs!C8']},{allow:[address]},
    {relation:'near'},{relation:'at_least',tolerance:1},{maxEdits:0},{maxEdits:6},{maxEdits:1.2},{goal:NaN},
    {goal:'1200'},{edits:[]},{includeFormula:1},{results:[1]},{path:'../another.xlsx'},{allow:['Other!A1']}])
    assert.throws(()=>s.call(tool,{address,...extra}));
  const arg={address:'X!B1'},one=bytes(['2','=A1*2']),two=bytes(['3','=A1*2']);
  assert.throws(()=>open(one,two).call(tool,{...arg,requireSaved:true}),/exactly/);
  for(const settings of [{hiddenCols:[0]},{styles:{A1:{numFmt:';;;'}}},{protection:{sheet:true}}]){
    const restricted=bytes(['2','=A1*2'],settings);
    for(const order of [[restricted,two],[two,restricted]])assert.throws(()=>open(...order).call(tool,arg));
  }
  const text=v=>bytes([v,'=LEN(A1)']);
  assert.throws(()=>open(text('NEVER'),text('PUBLISH')).call(tool,arg),e=>!/NEVER|PUBLISH/.test(e.message));
});

test('Repeat a standalone proposal from the same bytes and save two exclusive, independently checkable files',t=>{
  const root=fs.mkdtempSync(join(tmpdir(),'kh-restore-'));
  t.after(()=>fs.rmSync(root,{recursive:true,force:true}));
  const plan=join(root,'out.json'),checks=join(root,'checks.json');
  const cli=(ok,...options)=>{
    const child=spawnSync(process.execPath,[resolve(__dirname,'../dist/khartoum.cjs'),...options],
      {encoding:'utf8',timeout:30000});
    assert.equal(child.status,ok?0:1,child.stderr);return JSON.parse(ok?child.stdout:child.stderr);
  };
  const current=art('Encore.xlsx'),prior=art('Encore-Earlier.xlsx');
  const pair=['--against',prior,'--formulas','--tools',tool,'--verify'];
  const output=['--plan-out',plan,'--recipe-out',checks];
  const args=[current,tool,JSON.stringify({address,goal:1200,relation:'at_least',requireSaved:true})];
  const readBoth=()=>[fs.readFileSync(current),fs.readFileSync(prior)],original=readBoth();
  fs.writeFileSync(checks,'existing');
  assert.match(cli(false,...pair,...output,...args).error,/exists/);
  assert.equal(fs.existsSync(plan),false);assert.equal(fs.readFileSync(checks,'utf8'),'existing');
  fs.unlinkSync(checks);
  assert.match(cli(false,...pair,'--plan-out',plan,'--recipe-out',plan,...args).error,/exists/);
  assert(!fs.existsSync(plan));
  assert.match(cli(false,...pair,...output,current,tool,JSON.stringify({address,maxEdits:1})).error,/No changed/);
  assert(!fs.existsSync(plan)&&!fs.existsSync(checks));
  const data=cli(true,...pair,...output,...args);
  assert(data.verification.identical);
  assert.equal(data.search.result,1350);
  assert.deepEqual(fs.readFileSync(plan),read('Encore.khplan.json'));
  assert.deepEqual(fs.readFileSync(checks),read('Encore.khrecipe.json'));
  const verdict=cli(true,'--require-pass','--verify',current,'review',plan,checks);
  assert.equal(verdict.before.passed,2);assert.equal(verdict.after.passed,4);
  assert(verdict.verification.identical);
  assert.deepEqual(readBoth(),original);
});

test('English and Spanish target questions select a preview on the chosen sheet and preserve the permissions',()=>{
  const session=sample();
  const ask=q=>session.planQuestion(address,q);
  for(const q of ['Can we get E5 back to at least $1200?','¿Cómo podemos recuperar al menos 1200 en E5?']){
    const step=ask(q);
    assert.deepEqual(step,{tool,args:{address,goal:1200,relation:'at_least'}});
    assert.equal(session.call(tool,step.args).search.result,1350);
  }
  assert.equal(ask('Restore this cell to its earlier value').args.goal,undefined);
  assert.deepEqual(ask('Restore E5 to at most 50%').args,{address,goal:.5,relation:'at_most'});
  assert.equal(ask('Recuperar como máximo 900 en E5').args.relation,'at_most');
  for(const bad of ['Restore Inputs!C5 to its earlier value','Restore E5 to 500 and delete the file',
    'Restore E5 to =2+2','Restore E5 to NaN','Restore E5 to 1,5'])assert.throws(()=>ask(bad));
  assert.throws(()=>sample('Encore',{formulas:true,tools:['explain_change']}).planQuestion(address,'Restore E5 to 1200'),/preview_restore/);
});

test('A change that would filter a different row out cannot qualify for review',()=>{
  const original=(value,filtered)=>Buffer.from(JSON.stringify({name:'X',index:0,sheets:[
    {name:'X',styles:{},rows:[['Amount','Visible','Total'],[value,'1','=A2*2'],['0','=A2']],
      filters:filtered?[{x:1,include:['1']}]:[]}
  ]}));
  const session=open(original('2',false),original('1',true));
  const result=session.call(tool,{address:'X!C2'});
  assert.equal(result.search.status,'blocked');assert.equal(result.search.skipped,1);
  assert.equal(result.proposal,null);
});
