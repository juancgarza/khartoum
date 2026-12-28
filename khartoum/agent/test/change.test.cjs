'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const {resolve,join}=require('node:path'),{tmpdir}=require('node:os'),fs=require('node:fs');
const {spawnSync}=require('node:child_process'),create=require('../dist/workbook.cjs');
const tool='explain_change',address='Settlement!E5',args={address,includeValues:true};
const grant={formulas:true,tools:[tool]},kind='khartoum',now=46383.25;
const sheet=(name,rows,opts={})=>({name,rows,styles:{},...opts});
const file=sheets=>Buffer.from(JSON.stringify({name:'Test',index:0,sheets}));
function theater(seats='100',price='15',fee='20%'){
  return [sheet('Settlement',[[],[],[],[],['=Inputs!C5*Inputs!C6','','=A5*Inputs!C7','','=A5-C5']]),
    sheet('Inputs',[['NEVER-PUBLISH'],[],[],[],['','',''+seats],['','',''+price],['','',''+fee]])];
}
const earlier=theater(),current=theater('120','12','25%');
function open(before=earlier,after=current,permissions=grant){
  const baseline=before&&{kind,source:file(before),name:'Earlier'};
  return create().openWorkbook(file(after),kind,'Later',permissions,now,baseline);
}
const one=(row,extra={},name='Test')=>[sheet(name,[row],extra)];
function compare(left,right,cell='D1',a={},b={}){
  return open(one(left,a),one(right,b)).call(tool,{address:'Test!'+cell,includeValues:true});
}
test('An attached comparison verifies every combination and reveals numbers only when asked',()=>{
  const reader=open(earlier,current.toReversed());
  assert.deepEqual(reader.tools().map(t=>t.name),[tool]);
  const safe=reader.call(tool,{address});
  assert.deepEqual(Object.keys(safe).sort(),['address','basis','calculations','cells','combinations','formulas','inputs','items','orders','savedResults','untrustedData','verified']);
  for(const item of safe.items)assert.deepEqual(Object.keys(item),['address','path']);
  assert.doesNotMatch(JSON.stringify(safe),/1200|1080|NEVER|20%|25%|effect/);
  const full=reader.call(tool,args);
  assert.deepEqual([full.earlier,full.current,full.difference,full.residual],[1200,1080,-120,0]);
  assert.deepEqual([full.inputs,full.formulas,full.cells,full.combinations,full.orders,full.calculations],[3,3,6,8,6,16]);
  assert.deepEqual(full.items.map(c=>c.effect),[209.5,-255.5,-74]);
  assert.deepEqual(full.items.map(c=>c.reverted),[900,1350,1152]);
  assert.deepEqual(full.items.map(c=>c.alone),[240,-240,-75]);
  assert.deepEqual(full.items[1].path,['Inputs!C6','Settlement!A5',address]);
  assert.deepEqual(full.trials.map(t=>t.result),[1200,1440,960,1152,1125,1350,900,1080]);
  assert.deepEqual(reader.call(tool,args),full);
  assert.deepEqual(open(current,earlier).call(tool,args).items.map(c=>c.effect),[-209.5,255.5,74]);
  const same=open(current,current).call(tool,args);
  assert.deepEqual([same.inputs,same.difference,same.combinations,same.calculations],[0,0,1,2]);
  assert.doesNotMatch(JSON.stringify(full),/NEVER|=Inputs|=A5/);
});
test('Only an explicitly selected baseline, formula permission and a complete visible path grant this tool',()=>{
  for(const r of [open(null,current,{formulas:true}),open(earlier,current,{})]){
    assert(!r.tools().some(t=>t.name===tool));
    assert.throws(()=>r.call(tool,args),/unavailable/);
  }
  assert.throws(()=>open(null),/Attach/);
  assert.throws(()=>open(earlier,current,{tools:[tool]}),/formula/);
  assert.throws(()=>open().call(tool,{...args,baseline:'other.xlsx'}),/arguments/);
  assert.throws(()=>open(earlier,current,{...grant,sheets:['Settlement']}).call(tool,args),/calculation|visible/);
  for(const settings of [{hidden:true},{hiddenRows:[5]},{hiddenCols:[2]},{styles:{C6:{numFmt:';;;'}}},
      {rules:[{range:[2,5,2,5],rule:{type:'Formula',formula:'1=1',format:{numFmt:';;;'}}}]}]){
    const pair=theater();Object.assign(pair[1],settings);
    for(const [a,b] of [[pair,current],[current,pair]])assert.throws(()=>open(a,b).call(tool,args),
      e=>/visible|traceable|accessible/i.test(e.message)&&!/NEVER|Inputs|C6|1200|1080/.test(e.message));
  }
});
test('A mixed scenario cannot reveal masked data, new errors, or a value behind an inactive IF branch',()=>{
  const base=['1','1','9','=IF(A1=B1,0,C1)'],updated=['2','2','7',base[3]];
  const result=compare(base,updated);
  assert.equal(result.inputs,3);assert.equal(result.difference,0);
  assert(result.items.some(v=>v.address==='Test!C1'&&v.effect!==0));
  assert.throws(()=>compare(base,updated,'D1',{}, {hiddenCols:[2]}),/visible|traceable|accessible/);
  for(const opts of [{styles:{D1:{numFmt:'[>0];0'}}},{rules:[{range:[3,0,3,0],rule:{type:'Formula',formula:'A1<>B1',format:{numFmt:';;;'}}}]}])
    assert.throws(()=>compare(base,updated,'D1',opts),/visible/);
  const f='=IF(A1=B1,0,1/0)';
  assert.throws(()=>compare([...base.slice(0,3),f],[...updated.slice(0,3),f]),/every combination/);
});
test('Edited formulas, type changes, nonlocal references, large reads and too many changes stop attribution',()=>{
  const f='=SUM(A1:C1)',left=['2','3','4',f];
  for(const [right,pattern] of [
    [['4','3','4','=SUM(A1:C1)+1'],/formula changed/],
    [['4','3','4','2'],/formula/],
    [['4','3','secret',f],/same type/],
    [['4','3','TRUE',f],/same type/]
  ])assert.throws(()=>compare(left,right),pattern);
  for(const formula of ['=RAND()','=TODAY()+A1','=INDIRECT("A1")','=OFFSET(A1,0,0)','=A1+NOW()']){
    const row=['1','2','',formula];
    assert.throws(()=>compare(row,row),/traceable|numeric/);
  }
  const dense=[sheet('Test',[['1','=SUM(A1:A4097)'],...Array.from({length:4096},()=>['2'])])];
  assert.throws(()=>open(dense,dense).call(tool,{address:'Test!B1'}),/4,096/);
  const row=['1','2','3','4','5','6','=SUM(A1:F1)'];
  assert.throws(()=>compare(row,['7','8','9','10','11','12',row[6]],'G1'),/five inputs/);
});
test('Typed logical toggles, offsetting effects, a shared input and duplicate reads count once',()=>{
  const f='=IF(C1,A1+B1,A1-B1)';
  const r=compare(['2','3','TRUE',f],['2','4','FALSE',f]);
  assert.deepEqual([r.earlier,r.current,r.difference],[5,-2,-7]);
  assert.deepEqual(r.items.map(c=>c.effect).sort((a,b)=>a-b),[-7,0]);
  assert.equal(r.items.find(c=>c.address==='Test!C1').earlier,true);
  const g='=SUM(A1:B1)+A1+C1';
  const a=compare(['1','8','=A1*2',g],['2','4','=A1*2',g]);
  assert.deepEqual([a.cells,a.inputs,a.difference],[4,2,0]);
  assert.deepEqual(a.items.map(t=>t.effect),[4,-4]);
});

test('Identical endpoints cannot hide a difference in the workbook date systems on an intermediate trial',()=>{
  const formula='=IF(A1=B1,0,DATE(2026,1,1)*2)';
  const first=JSON.parse(file(one(['1','1',formula])));
  first.date1904=true;
  const r=create().openWorkbook(file(one(['2','2',formula])),kind,'Later',grant,now,
    {kind,source:Buffer.from(JSON.stringify(first)),name:'Earlier'});
  assert.throws(()=>r.call(tool,{address:'Test!C1'}),/identical inputs/);
});
test('Indexed numeric sheets use fresh tracked calculations. Quoted names and dollar references round trip',()=>{
  const build=(val)=>one([val,'=A1*2',...Array(150).fill('1')],{},"O'Neil");
  const result=open(build('4'),build('9')).call(tool,{address:"'O''Neil'!$B$1",includeValues:true});
  assert.equal(result.items[0].address,"'O''Neil'!A1");
  assert.equal(result.items[0].effect,10);
});
test('Independent permutation walks agree with the Blood weights for 1–5 changed inputs',()=>{
  let seed=731931;
  function draw(){
    seed=(1664525*seed+1013904223)>>>0;
    return (seed>>>12)%19-9;
  }
  const formula='=A1*B1+C1*D1*E1+IF(A1>B1,C1,-D1)';
  const evaluate=([a,b,c,d,e])=>a*b+c*d*e+(a>b?c:-d);
  for(let k=0;k<30;k++){
    const n=1+k%5,raw=Array.from({length:5},draw),after=raw.map((v,i)=>v+(i<n?draw()||1:0));
    const result=compare([...raw.map(String),formula],[...after.map(String),formula],'F1');
    const deltas=Array(n).fill(0);
    let count=0;
    function walk(current,remaining,path){
      if(!remaining.length){
        for(const [i,effect] of path)deltas[i]+=effect;
        count++;return;
      }
      for(const i of remaining){
        const next=current.slice();next[i]=after[i];
        walk(next,remaining.filter(j=>j!==i),[...path,[i,evaluate(next)-evaluate(current)]]);
      }
    }
    walk(raw,Array.from({length:n},(_,i)=>i),[]);
    assert.equal(result.orders,count);
    assert.equal(result.combinations,2**n);
    const fields=result.items.map(item=>item.address.charCodeAt(5)-65);
    assert.equal(new Set(fields).size,n);
    result.items.forEach((item,i)=>{
      assert(Math.abs(item.effect-deltas[fields[i]]/count)<1e-10);
      assert(item.low-1e-10<=item.effect&&item.effect<=item.high+1e-10);
    });
    for(const {mask,result:value} of result.trials){
      const mixed=raw.slice();
      fields.forEach((index,i)=>{if(mask&(1<<i))mixed[index]=after[index]});
      assert.equal(value,evaluate(mixed));
    }
  }
});
test('Question, CLI, fresh recipe and isolated batch share one read-only comparison',t=>{
  const dir=fs.mkdtempSync(join(tmpdir(),'kh-change-'));
  t.after(()=>fs.rmSync(dir,{recursive:true,force:true}));
  const initial=join(dir,'Initial.khartoum'),latest=join(dir,'Latest.khartoum'),recipe=join(dir,'Read.json');
  fs.writeFileSync(initial,file(earlier));fs.writeFileSync(latest,file(current));
  const cli=resolve(__dirname,'../dist/khartoum.cjs');
  const flags=['--tools',tool,'--formulas','--against',initial];
  function run(code,...argv){
    const c=spawnSync(process.execPath,[cli,...argv],{encoding:'utf8',timeout:45000});
    assert.equal(c.status,code,c.stderr);return JSON.parse(code===1?c.stderr:c.stdout);
  }
  for(const q of ['Why did E5 change?','Why did this drop?','¿Por qué cambió esta celda?','¿Qué cambió en E5?'])
    assert.deepEqual(open().planQuestion(address,q),{tool,args});
  assert.throws(()=>open().planQuestion(address,'Why did Inputs!C5 change?'),/selected/);
  const report=run(0,...flags,'--verify','--recipe-out',recipe,latest,'question',address,'Why did E5 change?');
  assert.equal(report.difference,-120);assert(report.verification.identical);
  assert.deepEqual(JSON.parse(fs.readFileSync(recipe)),{format:'khartoum.recipe/v1',steps:[{tool,args}]});
  const replay=run(0,...flags,'--verify',latest,'run',recipe);
  assert.deepEqual(replay.steps[0].result.items,report.items);assert(replay.verification.identical);
  const batch=run(0,...flags,'--verify','batch',recipe,latest,initial);
  assert.equal(batch.totals.observed,2);assert.equal(batch.totals.verified,2);
  assert.equal(batch.files[0].steps[0].combinations,8);
  assert.doesNotMatch(JSON.stringify(batch),/E5|Initial|Latest|Settlement|1080|1200|255\.5/);
  assert.match(run(1,latest,tool,address).error,/against/);
  assert.match(run(1,...flags,'--require-pass',latest,'run',recipe).error,/checks/);
  assert.equal(run(0,...flags,latest,tool,address).difference,undefined);
  assert.deepEqual(fs.readFileSync(initial),file(earlier));assert.deepEqual(fs.readFileSync(latest),file(current));
});

test('Text, literal date and blank substitutions explain counts without exporting their contents',()=>{
  const f='=COUNTIF(A1:B1,C1)';
  const left=['private red','private red','private red',f],right=['private blue','private red','private red',f];
  const result=compare(left,right);
  assert.deepEqual([result.earlier,result.current,result.inputs,result.items[0].effect,result.canRestore],[2,1,1,-1,false]);
  assert.deepEqual([result.items[0].earlierType,result.items[0].currentType,result.items[0].earlier,result.items[0].current],
    ['text','text',null,null]);
  assert.doesNotMatch(JSON.stringify(result),/private|red"|blue|COUNTIF/);
  const look='=IF(A1="A",1,0)';
  const marker=compare(['A',look],["'=NEVER(A9)",look],'B1');
  assert.equal(marker.difference,-1);assert.doesNotMatch(JSON.stringify(marker),/NEVER|A9/);
  const blank=compare(['','3','4','=SUM(A1:C1)'],['9','3','4','=SUM(A1:C1)']);
  assert.deepEqual([blank.items[0].earlierType,blank.current,blank.difference,blank.canRestore],['blank',16,9,false]);
  assert.equal(compare(['8','3','4','=SUM(A1:C1)'],['','3','4','=SUM(A1:C1)']).difference,-8);
  const style={styles:{A1:{numFmt:'yyyy-mm-dd'}}};
  const delta=compare(['45658','=A1-40000'],['45701','=A1-40000'],'B1',style,style);
  assert.deepEqual([delta.difference,delta.items[0].earlierType,delta.items[0].current],[43,'date',null]);
  assert.doesNotMatch(JSON.stringify(delta),/45658|45701/);
  assert.throws(()=>compare(left,right,'D1',{styles:{A1:{numFmt:';;;'}}}),/visible/);
});
test('A volatile neighbor cannot block a stable result. A volatile part of its own path must stop',()=>{
  const sum='=SUBTOTAL(9,A1:B1)';
  const result=compare(['2','3','=TODAY()',sum],['5','3','=TODAY()',sum]);
  assert.deepEqual([result.earlier,result.current,result.difference,result.canRestore],[5,8,3,true]);
  const isolated=compare(['1','=A1*2','=RAND()'],['2','=A1*2','=RAND()'],'B1');
  assert.equal(isolated.difference,2);
  const bad=['2','=TODAY()','=SUM(A1:B1)'];
  assert.throws(()=>compare(bad,bad,'C1'),/traceable/);
});

test('Large sparse regions include the union of positions and check full visibility before reading members',()=>{
  const src=(entries,hiddenRows=[])=>[{name:'Source',styles:{},hiddenRows,cells:entries},
    sheet('Totals',[['=SUM(Source!B:B)','=SUM(Source!$A$12:$XFD$12)']])];
  const a=src([[1,0,'5'],[1,1000000,'3'],[16000,11,'9']]);
  const b=src([[1,0,'2'],[1,1000000,'1'],[1,1048575,'10'],[16000,11,'1']]);
  const call=(a,b,addr)=>open(a,b).call(tool,{address:'Totals!'+addr,includeValues:true});
  const column=call(a,b,'A1');
  assert.deepEqual([column.cells,column.inputs,column.earlier,column.current,column.difference],[4,3,8,13,5]);
  assert.deepEqual(column.items.map(c=>c.effect).sort((x,y)=>x-y),[-3,-2,10]);
  assert.equal(column.items.find(c=>c.address==='Source!B1048576').earlierType,'blank');
  const row=call(b,a,'B1');
  assert.deepEqual([row.cells,row.inputs,row.earlier,row.current],[2,1,1,9]);
  for(const files of [[src(a[0].cells,[17000]),b],[a,src(b[0].cells,[70555])]]){
    assert.throws(()=>call(...files,'A1'),/visible|traceable/);
  }
});

test('A revised expression is a separate opt-in factor. All ordered changes agree in both directions',()=>{
  const version=theater('120','12','25%');
  version[0].rows[4][4]='=ROUND(A5-MAX(C5,400),2)';
  const session=open(earlier,version);
  assert.throws(()=>session.call(tool,args),/formula changed/);
  assert.throws(()=>session.call(tool,{...args,formula:'=2'}),/arguments/);
  const request={...args,includeFormula:true};
  const r=session.call(tool,request);
  assert.equal(r.revisedFormula,address);
  assert.deepEqual([r.earlier,r.current,r.difference,r.orders,r.calculations],[1200,1040,-160,24,32]);
  assert.deepEqual(r.items.map(t=>t.currentType),['formula','number','number','number']);
  assert.equal(r.items[0].earlier,null);assert.equal(r.items[0].current,null);
  assert.deepEqual(r.items.map(t=>t.reverted),[1080,800,1350,1040]);
  assert.deepEqual(r.items.map(t=>Math.round(t.effect*12)),[-857,2827,-3393,-497]);
  assert.equal(r.trials.filter(t=>t.earlierResult===t.result).length,16);
  assert.doesNotMatch(JSON.stringify(r),/ROUND|MAX|=A5/);
  assert.deepEqual(session.call(tool,request),r);
  const reverse=open(version,earlier).call(tool,request);
  for(const item of r.items){
    const other=reverse.items.find(v=>v.address===item.address);
    assert(Math.abs(item.effect+other.effect)<1e-10);
  }
});
test('Extend or shorten a subtotal. Test every newly reached cell before any expression can move',()=>{
  const a=['2','3','4','=SUM(A1:B1)','=D1*2'],b=['2','3','6','=SUM(A1:C1)',a[4]];
  const request={address:'Test!E1',includeValues:true,includeFormula:true};
  const call=(left=a,right=b,extra={})=>open(one(left,extra),one(right)).call(tool,request);
  const result=call();
  assert.deepEqual([result.cells,result.formulas,result.inputs,result.difference],[5,2,2,12]);
  assert.deepEqual(result.items.map(t=>t.effect),[10,2]);
  assert.deepEqual(result.items[1].path,['Test!C1','Test!D1','Test!E1']);
  assert.equal(call(b,a).difference,-12);
  assert.throws(()=>call(a,b,{hiddenCols:[2]}),/visible|accessible/);
  assert.throws(()=>call(a,b,{styles:{C1:{numFmt:';;;'}}}),/visible/);
  assert.throws(()=>call(a,[...b.slice(0,4),'=D1*3']),/one formula/);
  assert.throws(()=>call(a,['2','3','6','=SUM(A1:C1)+LEN("PRIVATE")',a[4]]),
    err=>/arithmetic/.test(err.message)&&!err.message.includes('PRIVATE'));
  assert.throws(()=>call(a,['2','3','6','=SUM(A1:C1)+INDIRECT("C1")',a[4]]),/traceable/);
  const different=call(a,['2','3','4',b[3],a[4]]);
  assert.equal(different.canRestore,false);assert.equal(different.items[0].effect,8);
});

test('Cached values are never evidence for a substitution. Strict comparison requires both original saved results',()=>{
  const {zipSync,unzipSync,strFromU8,strToU8}=require('fflate');
  const example=name=>fs.readFileSync(join(__dirname,'../../examples/Encore'+name+'.xlsx'));
  function cache(bytes,old,replacement){
    const data=unzipSync(bytes),key='xl/worksheets/sheet1.xml';
    const xml=strFromU8(data[key]),tag='<v>'+old+'</v>';
    assert.equal(xml.split(tag).length,2);
    data[key]=strToU8(xml.replace(tag,replacement));
    return zipSync(data);
  }
  const before=example('-Earlier'),after=example('');
  const call=(source=before,bytes=after)=>create().openWorkbook(bytes,'xlsx','Current',grant,now,
    {kind:'xlsx',source,name:'Earlier'});
  const strict={...args,requireSaved:true};
  const normal=call().call(tool,strict);
  assert.deepEqual(normal.savedResults,{earlier:'matched',current:'matched'});
  assert.equal(normal.basis,'recalculated');
  for(const [reader,earlier,current] of [
    [call(cache(before,1200,'<v>1200.01</v>')),'different','matched'],
    [call(cache(before,1200,'<v>1200.0000000002</v>')),'close','matched'],
    [call(cache(before,1200,'<v>826532</v>')),'different','matched'],
    [call(before,cache(after,1080,'<v>942888</v>')),'matched','different'],
    [call(cache(before,1200,''),cache(after,1080,'')),'unavailable','unavailable']
  ]){
    const full=reader.call(tool,args),safe=reader.call(tool,{address});
    for(const r of [full,safe])assert.deepEqual(r.savedResults,{earlier,current});
    assert.equal(full.difference,-120);assert.deepEqual(full.trials,normal.trials);
    assert.deepEqual(full.items,normal.items);
    assert.doesNotMatch(JSON.stringify([full,safe]),/1200\.01|1200\.0000|826532|942888/);
    assert.doesNotMatch(JSON.stringify(safe),/1080|1200|1350/);
    assert.throws(()=>reader.call(tool,strict),/Both files must have a saved result/);
  }
  // With a billion-dollar total the relative comparison alone would
  // accept a cent. Strict mode rejects even a sub-cent difference.
  function large(bytes,total,replacement){
    const data=unzipSync(bytes),key='xl/worksheets/sheet1.xml';
    const xml=strFromU8(data[key]);
    assert(xml.includes('<f>ROUND(A5-C5,2)</f>'));
    data[key]=strToU8(xml.replace('<f>ROUND(A5-C5,2)</f>','<f>ROUND(A5-C5,2)*1000000</f>'));
    return cache(zipSync(data),total,'<v>'+replacement+'</v>');
  }
  const billion=call(large(before,1200,'1200000000.01'),large(after,1080,'1080000000.00'));
  assert.deepEqual(billion.call(tool,args).savedResults,{earlier:'close',current:'matched'});
  assert.throws(()=>billion.call(tool,strict),/exactly matching/);
  assert.throws(()=>open().call(tool,strict),/Both files must have a saved result/);
  assert.throws(()=>open().call(tool,{...args,requireSaved:1}),/arguments/);
});

test('Revised criteria are kept private and do not grant access to the unused half of a range',()=>{
  const request={address:'Test!D1',includeValues:true,includeFormula:true};
  const a=one(['9','7','3','=COUNTIF(A1:B1,">5")']);
  const b=one(['4','7','8','=COUNTIF(A1:C1,">=7")']);
  const result=open(a,b).call(tool,request);
  assert.deepEqual([result.earlier,result.current,result.cells,result.combinations,result.orders],[2,2,4,8,6]);
  const value=Object.fromEntries(result.items.map(e=>[e.address,e.effect]));
  assert.equal(value['Test!A1'],-1);assert.equal(value['Test!C1'],0.5);assert.equal(value['Test!D1'],0.5);
  assert.doesNotMatch(JSON.stringify(result),/COUNTIF|>=7|>5/);
  const privateRule=one(['4','7','8','=IF(A1<5,SUM(B1:C1),COUNTIF(B1:C1,"private ""quote"""))']);
  const redacted=open(a,privateRule).call(tool,request);
  assert.equal(redacted.current,15);
  assert.doesNotMatch(JSON.stringify(redacted),/private|quote|COUNTIF|IF\(/);
  const hidden=structuredClone(a);hidden[0].hiddenCols=[2];
  assert.throws(()=>open(hidden,b).call(tool,request),/visible/);
  const indirect=one(['4','7','8','=IF(A1<5,SUM(B1:C1),INDIRECT("B1"))']);
  assert.throws(()=>open(a,indirect).call(tool,request),/traceable/);
  const dormant=one(['4','7','8','=IF(A1<5,SUM(B1:C1),RAND())']);
  assert.throws(()=>open(a,dormant).call(tool,request),/traceable/);
});
test('A revised lookup can cross approved sheets even when the tabs move. Both versions must grant every reference',()=>{
  const key="Values' desk";
  const old='=VLOOKUP(A1,\'Values\'\' desk\'!A1:B2,2,FALSE)';
  const next='=INDEX(\'Values\'\' desk\'!C1:C2,MATCH(A1,\'Values\'\' desk\'!A1:A2,0))';
  const version=(formula,tab={},n='9')=>[sheet('Summary',[['k2',formula]]),
    sheet(key,[['k1','3','8'],['k2','5',n]],tab)];
  const left=version(old),right=version(next,{},'15').toReversed();
  const request={address:'Summary!B1',includeFormula:true,includeValues:true};
  const r=open(left,right).call(tool,request);
  assert.deepEqual([r.earlier,r.current,r.inputs,r.orders,r.combinations],[5,15,2,2,4]);
  assert.deepEqual(r.items.map(e=>e.effect),[7,3]);
  assert.doesNotMatch(JSON.stringify(r),/VLOOKUP|INDEX|MATCH|k2/);
  assert.deepEqual(open(right,left).call(tool,request).items.map(e=>e.effect),[-7,-3]);
  for(const file of [version(old,{hiddenCols:[2]}),version(old,{hiddenRows:[0]}),version(old,{hidden:'hidden'}),
    version(old,{styles:{C2:{numFmt:';;;'}}})]){
    assert.throws(()=>open(file,right).call(tool,request),/visible|traceable|arithmetic/);
  }
  assert.throws(()=>open(left,right,{...grant,sheets:['Summary']}).call(tool,request),/visible|traceable|arithmetic/);
});
test('A revised conditional total checks hidden rows even in sparse whole columns',()=>{
  const version=(f,s={})=>[sheet('Total',[[f]]),sheet('Rows',[['3','7'],['4','9'],['5','14']],s)];
  const original='=SUM(Rows!B1:B2)',current='=SUMIFS(Rows!B:B,Rows!A:A,">=4")';
  const request={address:'Total!A1',includeValues:true,includeFormula:true};
  const r=open(version(original),version(current)).call(tool,request);
  assert.deepEqual([r.earlier,r.current,r.difference,r.inputs,r.revisedFormula],[16,23,7,1,'Total!A1']);
  assert.equal(r.canRestore,false);
  assert.throws(()=>open(version(original,{hiddenRows:[10000]}),version(current)).call(tool,request),/visible/);
  const shadow=version(current);shadow[1].rows[2][1]='=11+3';
  assert.throws(()=>open(version(original),shadow).call(tool,request),/formula/);
});

test('Large sheets retain Stop If True precedence, hidden values and the full paired calculation',()=>{
  const color={range:[0,0,0,1048575],rule:{type:'Formula',formula:'A1>0',stop_if_true:true,
    format:{font:{color:'#188259'}}}};
  const mask={range:[0,0,0,1048575],rule:{type:'Formula',formula:'1=1',format:{numFmt:';;;'}}};
  const make=(n,rules,f='=A1*2')=>[sheet('Items',[[n,f],...Array.from({length:2100},()=>['1'])],{rules})];
  const request={address:'Items!B1',includeValues:true};
  const compare=(a,b)=>open(a,b).call(tool,request);
  const left=make('4',[mask,color]),right=make('7',[mask,color]);
  const r=compare(left,right);
  assert.deepEqual([r.earlier,r.current,r.difference,r.inputs,r.calculations],[8,14,6,1,4]);
  assert.throws(()=>compare(left,make('-4',[mask,color])),/visible/);
  assert.throws(()=>compare(make('4',[color,mask]),right),/visible/);
  const changed=make('7',[color],'=IF(A1>0,A1*2,TODAY())');
  assert.throws(()=>compare(left,changed),/traceable/);
  const observed=compare(make('4',[color]),make('7',[color]));
  assert.deepEqual(observed,r);
});
