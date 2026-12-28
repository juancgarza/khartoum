'use strict';
const {test}=require('node:test'),assert=require('node:assert/strict'),create=require('../dist/workbook.cjs');
function open(compatibilityVersion){
  const sheet={name:'Text',styles:{},rows:[
    ['🐎','=MID(A1,1,1)','=MID(A1,2,1)','=B1&C1','=EXACT(B1,C1)','=EXACT(B1,"�")'],
    ['\ud83d','\udc0e','=CONCAT(A2:B2)','=EXACT(D1,C2)']
  ]};
  const bytes=Buffer.from(JSON.stringify({name:'Fragments',index:0,sheets:[sheet],compatibilityVersion}));
  return create().openWorkbook(bytes,'khartoum','Fragments',{formulas:true,tools:['read_range','check_cells']},46383.25);
}
const read=(r,range)=>JSON.parse(JSON.stringify(r.call('read_range',{range}))).cells.map(c=>c.value);
test('JSON reads and checks keep isolated text units distinct in legacy workbooks',()=>{
  const r=open(1);
  assert.deepEqual(read(r,'Text!A1:F1'),['🐎','\ud83d','\udc0e','🐎',false,false]);
  assert.deepEqual(read(r,'Text!A2:D2'),['\ud83d','\udc0e','🐎',true]);
  const checks=['\ud83d','\udc0e','🐎'].map((expected,i)=>({address:'Text!'+'BCD'[i]+'1',expected}));
  assert.equal(r.call('check_cells',{checks}).ok,true);
  assert.equal(r.call('check_cells',{checks:[{address:'Text!B1',expected:'�'}]}).ok,false);
});
test('Compatibility Version 2 still reads one full code point first',()=>{
  assert.deepEqual(read(open(2),'Text!A1:F1'),['🐎','🐎','','🐎',false,false]);
});
