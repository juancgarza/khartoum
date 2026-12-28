const ExcelJS=require('exceljs');
require('./harness.cjs')('Array operators, spills and XLSX interchange',async({p,run,assert,openFile,exportFile,press,click,menu})=>{
  await run(()=>loadBook({name:'Calendar',index:0,sheets:[
    sheet('Dates',[['=DATE(2026,1,7)','=TEXT(A1,"dddd, d mmmm")','=TEXT(A1,"[$-409]mmmm")','=A1+1']])
  ]}));
  const calendar=()=>run(()=>[model.getCell(0,1,1).text,valueAt(1,0),valueAt(2,0),model.getCell(0,1,4).text]);
  const [day]=await calendar();
  const en=[day,'Wednesday, 7 January','January',String(Number(day)+1)];
  assert.deepEqual(await calendar(),en);
  await menu('Data','Date & region…');
  await p.getByLabel('Calendar language').selectOption('es');
  await click('Recalculate');
  assert.deepEqual(await calendar(),[day,'miércoles, 7 enero',...en.slice(2)]);
  assert.equal(await run(()=>JSON.parse(serializeBook()).calendarLanguage),'es');
  await press('Control+z');assert.deepEqual(await calendar(),en);
  await run(()=>loadBook({name:'Regional',index:0,sheets:[sheet('Report',[[
    '=LENB("서울 2")','=DOLLAR(1234.5)','=FIXED(1234.5,1)','=TEXT(DATE(2026,1,7),"mmmm dddd")',
    '=INDEX(GROUPBY({1;1;2},{9;3;7},SUM),3,1)','=ASC("Ａ１")','=DBCS("Ｂ2")']])]}));
  const regional=()=>run(()=>seq(7).map(x=>valueAt(x,0)));
  const us=['4','$1,234.50','1,234.5','January Wednesday','Total','Ａ１','Ｂ2'];
  const ko=['6','₩1,234.50','1,234.5','1월 수요일','합계','A1','Ｂ２'];
  assert.deepEqual(await regional(),us);
  await menu('Data','Date & region…');
  await p.getByLabel('Calendar language').selectOption('ko');
  await p.getByLabel('Formula region').selectOption('ko-KR');
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-region.png'});
  await click('Recalculate');assert.deepEqual(await regional(),ko);
  assert.deepEqual(await run(()=>[JSON.parse(serializeBook()).region,trialModel().region,previewModel().region]),
    ['ko-KR','ko-KR','ko-KR']);
  await press('Control+z');assert.deepEqual(await regional(),us);
  await press('Control+y');assert.deepEqual(await regional(),ko);
  await menu('Data','Date & region…');
  await p.getByLabel('Formula region').selectOption('de-DE');
  await click('Recalculate');
  assert.deepEqual(await regional(),['4','1.234,50 €','1.234,5','1월 수요일','Gesamt','Ａ１','Ｂ2']);
  const pairs=[
    ['@A:A+5','_xlfn.SINGLE(A:A)+5'],
    ['SUM(A1#,B2#)','SUM(_xlfn.ANCHORARRAY(A1),_xlfn.ANCHORARRAY(B2))'],
    ["@'O''Neil @'!$B$2#","_xlfn.SINGLE(_xlfn.ANCHORARRAY('O''Neil @'!$B$2))"],
    ['@SEQUENCE(4,1,2)+8','_xlfn.SINGLE(_xlfn.SEQUENCE(4,1,2))+8'],
    ['@INDEX(A1:C4,0,2)*3','_xlfn.SINGLE(INDEX(A1:C4,0,2))*3'],
    ['@Orders[Stock]','_xlfn.SINGLE(Orders[Stock])'],
    ['@Orders[[#Data],[Qty]]','_xlfn.SINGLE(Orders[[#Data],[Qty]])'],
    ['SUM(Orders[@Qty],@A:A)','SUM(Orders[[#This Row],[Qty]],_xlfn.SINGLE(A:A))'],
    ['@{1,2;3,4}','_xlfn.SINGLE({1,2;3,4})'],
    ['"🐴 @ A1# "&@B2','"🐴 @ A1# "&_xlfn.SINGLE(B2)'],
    ['"_xlfn.SINGLE(A1#) ""@"&" #REF!"','"_xlfn.SINGLE(A1#) ""@"&" #REF!"'],
    ['@IF(A2>3,B1#,C1#)','_xlfn.SINGLE(IF(A2>3,_xlfn.ANCHORARRAY(B1),_xlfn.ANCHORARRAY(C1)))']
  ];
  for(const [local,excel] of pairs){
    const result=await run(([a,b])=>[encodeFormula(a),decodeFormula(b)], [local,excel]);
    assert.deepEqual(result,[excel,'='+local],local);
  }
  const source=new ExcelJS.Workbook();
  const ws=source.addWorksheet('Stock @');
  ws.addRows([[3,10],[2,20],[1,30]]);
  const second=source.addWorksheet('View');
  second.getCell('A2').value={formula:"_xlfn.SINGLE('Stock @'!B1:B3)",result:1111};
  second.getCell('B2').value={formula:'_xlfn.SINGLE(_xlfn.SEQUENCE(3,2,42))',result:1111};
  await openFile('Independent.xlsx',Buffer.from(await source.xlsx.writeBuffer()));
  await p.waitForFunction(()=>book.name==='Independent');
  assert.deepEqual(await run(()=>[model.getCell(1,2,1).text,model.getCell(1,2,2).text]),['20','42']);
  await run(()=>loadBook({name:'Signals',index:0,sheets:[
    sheet('Main',[
      ['3','=SEQUENCE(A1,1,10,5)','=SUM(B1#)','=ISREF(B1#)','=SEQUENCE(1,1,7)','=ROWS(E1#)'],
      ['','','=@B1#','=@B:B','=@SEQUENCE(3,2,50)','=SUM(E1#)'],
      ['','','=SUM(ROW(B1#))','=@B:B','=@A1:A2','=@(A1:A3+1)']
    ]),
    sheet('Other',[['=SUM(Main!B1#)'],['=@Main!B1#']])
  ]}));
  const values=()=>run(()=>[valueAt(2,0),valueAt(3,0),valueAt(5,0),valueAt(2,1),valueAt(3,1),
    valueAt(4,1),valueAt(5,1),valueAt(2,2),valueAt(3,2),valueAt(4,2),valueAt(5,2),
    model.getCell(1,1,1).text,model.getCell(1,2,1).text]);
  const initial=['45','TRUE','1','15','15','50','7','6','20','#VALUE!','4','45','15'];
  assert.deepEqual(await values(),initial);
  await run(()=>writeCells(()=>set(0,0,'1')));
  assert.deepEqual(await run(()=>[valueAt(2,0),valueAt(3,0),valueAt(2,1),valueAt(1,1),model.getCellArrayStructure(0,1,2)]),
    ['10','TRUE','10','',{DynamicAnchor:[1,1]}]);
  await run(()=>writeCells(()=>set(0,0,'3')));
  assert.deepEqual(await values(),initial);
  const saved=await exportFile('Excel workbook (.xlsx)'),reader=new ExcelJS.Workbook();
  await reader.xlsx.load(saved);
  const sheet1=reader.getWorksheet('Main');
  assert.equal(sheet1.getCell('B1').value.ref,'B1:B3');
  assert.equal(sheet1.getCell('E1').value.ref,'E1');
  assert.equal(sheet1.getCell('C1').formula,'SUM(_xlfn.ANCHORARRAY(B1))');
  assert.equal(sheet1.getCell('C2').formula,'_xlfn.SINGLE(_xlfn.ANCHORARRAY(B1))');
  assert.equal(sheet1.getCell('C2').result,15);
  assert.equal(sheet1.getCell('D2').formula,'_xlfn.SINGLE(B:B)');
  await openFile('Reloaded.xlsx',saved);
  await p.waitForFunction(()=>book.name==='Reloaded');
  assert.deepEqual(await values(),initial);
  assert.deepEqual(await run(()=>[raw(2,0),raw(2,1),raw(4,1),raw(5,2)]),['=SUM(B1#)','=@B1#','=@SEQUENCE(3,2,50)','=@(A1:A3+1)']);
});
