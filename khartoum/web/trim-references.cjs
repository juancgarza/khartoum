'use strict';
const fs=require('node:fs'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Trim references, editing, spill bounds and Excel future operators',
async({run,p,go,press,assert,exportFile,openFile})=>{
  await run(()=>loadBook({name:'Limits',index:0,sheets:[
    sheet('Ledger',[
      ['','=LEN(A:.A)','=SUM(A.:.A)','=ROWS(A1.:A8)','=TRIMRANGE(A1:A9)','=ROWS(A.:.A)'],
      ['Two','','=SUM($A1.:.A$4)',"=SUM('Log 2'!1.:.5)",'','=ROWS(A1:.A8)'],
      ['','','="A1.:.A9"',"=SUM('Log 2'!B:.B)",'','=COLUMNS(A1.:.A8)'],
      ['7']
    ]),
    sheet('Log 2',[[],['','3'],['','4']])
  ]}));
  const values=()=>run(()=>[
    Array.from({length:5},(_,y)=>valueAt(1,y)),
    Array.from({length:3},(_,y)=>valueAt(2,y)),
    Array.from({length:3},(_,y)=>valueAt(3,y)),
    Array.from({length:4},(_,y)=>valueAt(4,y)),
    Array.from({length:3},(_,y)=>valueAt(5,y))
  ]);
  const original=[['0','3','0','1',''],['7','7','A1.:.A9'],['7','7','7'],['Two','0','7',''],['3','4','1']];
  assert.deepEqual(await values(),original);
  await go('A5');await p.keyboard.type('11');await press('Enter');
  assert.deepEqual(await values(),[['0','3','0','1','2'],['18','7','A1.:.A9'],original[2],['Two','0','7','11'],['4','5','1']]);
  await press('Control+z');assert.deepEqual(await values(),original);
  await go('G2');await p.keyboard.type('=SUM(A1.:.A4');await press('F4');
  assert.equal(await p.inputValue('#formula'),'=SUM($A$1.:.$A$4');
  await p.keyboard.type(')');await press('Enter');
  assert.deepEqual(await run(()=>[raw(6,1),valueAt(6,1)]),['=SUM($A$1.:.$A$4)','7']);
  assert.deepEqual(await run(()=>[
    translated('=SUM($A1.:.C$7,A:.B,1.:5)',2,2),
    cycleReference('=SUM(1.:.8)',7,7)[0],
    cycleReference('=SUM(A:.B)',7,7)[0],
    formulaPunctuation('=SUM(1.:.8,1.4,A:.B)',{formulaSyntax:'decimalComma'},true)
  ]),['=SUM($A3.:.E$7,C:.D,3.:7)','=SUM($1.:.$8)','=SUM($A:.$B)','=SUM(1.:.8;1,4;A:.B)']);
  const pairs=[
    ['SUM($A$1.:.C5)','SUM(_xlfn._TRO_ALL($A$1:C5))'],
    ["@'Log 2'!$A.:$B","_xlfn.SINGLE(_xlfn._TRO_LEADING('Log 2'!$A:$B))"],
    ["SUM('O''Brien'!4:.$9,A2#)","SUM(_xlfn._TRO_TRAILING('O''Brien'!4:$9),_xlfn.ANCHORARRAY(A2))"],
    ['"🐴 A1.:.A5"&"_xlfn._TRO_TRAILING(A:A)"','"🐴 A1.:.A5"&"_xlfn._TRO_TRAILING(A:A)"'],
    ['SUM(Orders[A1.:.A2],$A:.A)','SUM(Orders[A1.:.A2],_xlfn._TRO_TRAILING($A:A))']
  ];
  for(const [local,excel] of pairs){
    const result=await run(([a,b])=>[encodeFormula(a),decodeFormula(b),canonicalFormula(formulaR1C1('='+a,5,3),5,3,true)], [local,excel]);
    assert.deepEqual(result,[excel,'='+local,'='+local],local);
  }
  assert.equal(await run(()=>decodeFormula('_xlfn._TRO_ALL(Revenue)')),'=TRIMRANGE(Revenue,3,3)');
  assert.equal(await run(()=>formulaR1C1('=ROWS(B.:.B)',0,0)),'=ROWS(C[1].:.C[1])');
  const bytes=await exportFile('Excel workbook (.xlsx)'),xml=strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/TrimReferences.xlsx',bytes);
  for(const text of ['_xlfn._TRO_LEADING(A1:A8)','_xlfn._TRO_TRAILING(A:A)','_xlfn._TRO_ALL($A1:A$4)','_xlfn.TRIMRANGE(A1:A9)'])
    assert.ok(xml.includes(text),text);
  await openFile('Resized.xlsx',bytes);await p.waitForFunction(()=>book.name==='Resized');
  assert.deepEqual(await values(),original);
  assert.deepEqual(await run(()=>[raw(1,0),raw(3,1),raw(6,1)]),['=LEN(A:.A)',"=SUM('Log 2'!1.:.5)",'=SUM($A$1.:.$A$4)']);
  await run(()=>change(()=>set(0,5,'75')));
  assert.deepEqual(await run(()=>[valueAt(2,0),valueAt(5,0),valueAt(4,4)]),['82','5','75']);
});
