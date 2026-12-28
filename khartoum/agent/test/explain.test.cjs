'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict');
const fs=require('node:fs'),{resolve}=require('node:path');
const create=require('../dist/workbook.cjs'),{open,replay}=require('../api.cjs');
const file=resolve(__dirname,'../../examples/Matinee.xlsx');
const grant={formulas:true,tools:['explain_formula']};
const tab=(name,rows,rest={})=>({name,rows,styles:{},...rest});
function reader(sheets,permissions=grant,extra={}){
  const bytes=Buffer.from(JSON.stringify({name:'Test',index:0,sheets,...extra}));
  return create().openWorkbook(bytes,'khartoum','test',permissions,46383.25);
}
const why=(s,address,extra)=>s.call('explain_formula',{address,...extra});
test('Explanations require both grants even for saved recipes. Replaying reads the same evidence with a new instance',()=>{
  const plain=open(file),s=open(file,grant),address='Orders!E3';
  const job={format:'khartoum.recipe/v1',steps:[{tool:'explain_formula',args:{address}}]};
  assert(!plain.tools().some(t=>t.name==='explain_formula'));
  assert.throws(()=>why(plain,address),/unavailable/);
  assert.throws(()=>open(file,{tools:['explain_formula']}),/formula access/);
  assert.throws(()=>why(open(file,{formulas:true,tools:['read_range']}),address),/unavailable/);
  assert.throws(()=>replay(plain,job),/unavailable/);
  const receipt=replay(s,job),r=receipt.steps[0].result;
  assert.equal(r.source,'=[@Seats]*[@Price]');
  assert.equal(r.result.value,48);assert.equal(r.result.display,'$48');assert(!r.limited);
  assert.deepEqual(r.inputs.map(i=>[i.address,i.field,i.result.value]),[['Orders!C3','Seats',2],['Orders!D3','Price',24]]);
  assert.equal(r.items.at(-1).operator,'*');assert(r.items.at(-1).final);
  assert(s.verify(job,receipt).identical);
  assert.throws(()=>s.recipes.assertions(job),/observation/);
  const p=why(s,address,{limit:1});
  assert.deepEqual(p.items,r.items.slice(0,1));assert.equal(p.next,1);
  assert.deepEqual(why(s,address,{offset:p.next}).items,r.items.slice(1));
  for(const v of [{limit:33},{offset:-1},{source:'=99'},{formulas:true}])assert.throws(()=>why(s,address,v),/Invalid arguments/);
  assert.throws(()=>why(s,'Orders!C3'),/formula/);
  assert.throws(()=>why(s,'Orders!C3:E3'),/single cell/);
});
test('Executed decisions exclude unused errors and inactive inputs. Array and function arguments stay in evaluation order',()=>{
  const s=reader([tab('Calc',[
    ['=IF(A2>0,B2+1,C2/0)','=IFNA(NA(),8)','=IFERROR(12/0,7)','=LET(tax,3,SEQUENCE(2,1,tax*2))'],
    ['1','5','90'],['=IF({TRUE,FALSE},A2,B2)'],['=SUM(A2:C2)'],['=IF(FALSE,2)'],
    ['=ROUND(2 * 10%, 2)'],['="🍎"&"a"'],['=ABS(-4)'],['=1/0']
  ])]);
  const conditional=why(s,'Calc!A1');
  assert.deepEqual(conditional.inputs.map(r=>r.address),['Calc!A2','Calc!B2']);
  assert.deepEqual(conditional.items.filter(i=>i.kind==='decision').map(i=>i.choice),[2]);
  assert(!conditional.items.some(i=>i.error));assert.equal(conditional.result.value,6);
  assert.equal(why(s,'Calc!B1').result.value,8);
  assert.match(why(s,'Calc!C1').items.find(i=>i.kind==='decision').description,/fallback/);
  assert(why(s,'Calc!C1').items.some(i=>i.error==='#DIV/0!'));
  const array=why(s,'Calc!D1');assert.equal(array.items.at(-1).rows,2);assert.equal(array.result.value,6);
  assert.equal(why(s,'Calc!A3').items.find(i=>i.kind==='decision').choice,'array');
  assert.equal(why(s,'Calc!A4').inputs[0].address,'Calc!A2:C2');
  assert.equal(why(s,'Calc!A5').items.find(i=>i.kind==='decision').choice,'default');
  assert.match(why(s,'Calc!A6').items.at(-1).description,/2 decimal places/);
  assert.match(why(s,'Calc!A7').items.at(-1).description,/🍎" and "a"/);
  assert.equal(why(s,'Calc!A8').items.at(-1).name,'ABS');
  assert.equal(why(s,'Calc!A9').items.at(-1).error,'#DIV/0!');
});
test('A permitted result cannot expose intermediate values from hidden, protected, dynamically addressed or ungranted data',()=>{
  const publicTab=tab('Public',[
    ['=LEN(Private!A1)','=LEN(A3)','=LEN(D1)','top secret'],
    ['=LEN(INDIRECT("A3"))','=LEN(OFFSET(A2,1,0))','=LEN(Vault!A1)'],
    ['top secret'],['=COUNTA(A2:A5)','=IF(0,Private!A1,9)','=LEN(A5)'],
    ['="top secret"'],['=LEN(A5&"")'],['=COUNTIF(A2:A5,"*")'],
    ['=IFERROR(Private!B1,3)']
  ],{hiddenRows:[2],hiddenCols:[3],protection:{sheet:true},styles:{A5:{hideFormula:true}}});
  const sheets=[publicTab,tab('Private',[['top secret','=1/0']]),tab('Vault',[['top secret']],{hidden:true})];
  const s=reader(sheets,{...grant,sheets:['Public']});
  for(const cell of ['A1','B1','C1','A2','B2','C2','A4','B4','C4','A6','A7','A8']){
    const result=why(s,'Public!'+cell);
    assert(result.limited,cell);
    assert.deepEqual(result.inputs,[]);assert.deepEqual(result.items,[]);
    assert.doesNotMatch(JSON.stringify(result),/top secret/i);
  }
  for(const addr of ['Private!A1','Vault!A1','Public!A5','Public!A3','Public!D1'])assert.throws(()=>why(s,addr));
  const full=why(reader(sheets),'Public!A1');
  assert(!full.limited);assert.equal(full.inputs[0].result.value,'top secret');
});
test('Dynamic spill and defined-name inputs are withheld. Text strings with # and harmless table selectors still work',()=>{
  const s=reader([tab('Data',[['=SEQUENCE(3)','=SUM(A1#)','=LEN("99#")','=LEN(secret)'],[],[]],
    {hiddenRows:[1]})],grant,{names:[{name:'secret',formula:'="classified"'}]});
  const spill=why(s,'Data!B1'),named=why(s,'Data!D1');
  assert(spill.limited);assert.deepEqual(spill.items,[]);
  assert(named.limited);assert.doesNotMatch(JSON.stringify(named),/classified/);
  const text=why(s,'Data!C1');assert.equal(text.result.value,3);assert(!text.limited);
});
test('The CLI saves only the requested address, and verifies and replays an explanation under a fresh formula grant',t=>{
  const dir=fs.mkdtempSync(resolve(require('node:os').tmpdir(),'kh-explain-'));
  t.after(()=>fs.rmSync(dir,{recursive:true,force:true}));
  const recipe=resolve(dir,'why.khrecipe.json'),cli=resolve(__dirname,'../dist/khartoum.cjs');
  const run=(...args)=>require('node:child_process').spawnSync(process.execPath,[cli,...args],{encoding:'utf8',timeout:30000});
  const shot=run('--formulas','--verify','--recipe-out',recipe,file,'explain_formula','Orders!E3');
  assert.equal(shot.status,0,shot.stderr);assert(JSON.parse(shot.stdout).verification.identical);
  assert.deepEqual(JSON.parse(fs.readFileSync(recipe)).steps,[{tool:'explain_formula',args:{address:'Orders!E3'}}]);
  assert.match(run(file,'run',recipe).stderr,/unavailable/);
  const read=run('--formulas','--verify',file,'run',recipe);
  assert.equal(read.status,0,read.stderr);assert.equal(JSON.parse(read.stdout).steps[0].result.result.value,48);
});
