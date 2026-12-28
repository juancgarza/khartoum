'use strict';
const fs=require('node:fs');
const {unzipSync,zipSync,strFromU8,strToU8}=require('fflate');
const ExcelJS=require('exceljs');
require('./harness.cjs')('1904 date system, serials, worksheet tools and Excel interoperability',
async({p,run,assert,menu,press,click,go,openFile,exportFile})=>{
  const wb=new ExcelJS.Workbook();wb.properties.date1904=true;
  const src=wb.addWorksheet('Calendar');
  src.addRow(['Day','Serial','Calendar','Value','Offset','Clock']);
  for(const [i,n,expected] of [[2,0,'1904-01-01'],[3,59,'1904-02-29'],[4,60,'1904-03-01'],[5,43889,'2024-02-29']]){
    src.getCell('A'+i).value=n;src.getCell('A'+i).numFmt='yyyy-mm-dd';
    src.getCell('B'+i).value={formula:'A'+i,result:888};
    src.getCell('C'+i).value={formula:'TEXT(A'+i+',"yyyy-mm-dd")',result:'Wrong'};
    src.getCell('D'+i).value={formula:'DATEVALUE("'+expected+'")',result:999};
    src.getCell('E'+i).value={formula:'D'+i+'-B'+i,result:444};
  }
  src.getCell('F2').value=.5;src.getCell('F2').numFmt='h:mm:ss';
  src.getCell('F3').value=-.25;src.getCell('F3').numFmt='[hh]:mm';
  src.getCell('G1').value={formula:'DATE(1904,1,1)',result:333};
  src.getCell('G2').value={formula:'TODAY()',result:115665};
  src.getCell('G3').value={formula:'EDATE(A3,1)',result:992};
  src.getCell('G4').value={formula:'WORKDAY(A2,1)',result:16};
  src.getCell('H5').value={formula:'TEXT(A5,"dd/mm/bbbb")',result:'Wrong'};
  src.getCell('A6').value=10;
  const files=unzipSync(await wb.xlsx.writeBuffer()),path='xl/worksheets/sheet1.xml';
  const sourceXml=strFromU8(files[path])
    .replace(/<c r="A6"[^>]*>.*?<\/c>/,'<c r="A6" t="d"><v>1904-03-01T12:00:00Z</v></c>')
    .replace('</sheetData>','</sheetData><dataValidations count="1"><dataValidation type="date" sqref="I1"><formula1>0</formula1><formula2>60</formula2></dataValidation></dataValidations>');
  files[path]=strToU8(sourceXml);
  await openFile('Calendar.xlsx',Buffer.from(zipSync(files)));
  await p.waitForFunction(()=>book.name==='Calendar');
  const visible=()=>run(()=>[1,2,3,4].map(y=>[renderedValue(valueAt(0,y),numberAt(0,y),styleAt(0,y)),valueAt(2,y)]));
  const rawCells=()=>run(()=>[1,2,3,4].map(y=>[0,1,3,4].map(x=>numberAt(x,y))));
  const check=async()=>{
    assert.deepEqual(await run(()=>[book.date1904,model.date1904,trialModel().date1904,previewModel().date1904]),[true,true,true,true]);
    assert.deepEqual(await rawCells(),[0,59,60,43889].map(n=>[n,n,n,0]));
    assert.deepEqual(await visible(),['1904-01-01','1904-02-29','1904-03-01','2024-02-29'].map(s=>[s,s]));
    assert.equal(await run(()=>valueAt(7,4)),'29/02/2567');
    assert.deepEqual(await run(()=>[numberAt(0,5),numberAt(6,0),numberAt(6,2),numberAt(6,3)]),[60.5,0,88,3]);
    assert.equal(await run(()=>numberAt(6,1)===Math.floor(model.lastCalculation)-1462),true);
    assert.deepEqual(await run(()=>[1,2].map(y=>renderedValue(valueAt(5,y),numberAt(5,y),styleAt(5,y)))),['12:00:00','-06:00']);
    assert.deepEqual(await run(()=>[validationAt(8,0).first,validationAt(8,0).second]),[0,60]);
  };
  await check();
  assert.deepEqual(await run(()=>[
    excelDate('1904-01-01'),groupDate(59),filterDateParts(59).slice(0,3),
    filterDateLimits('thisMonth',1462+59),pivotCacheValue({type:1,text:'59'},{format:'date'}).v,
    forecastCadence([0,31,60],{}).label,seriesNumbers([{mode:'month',seeds:[30],count:3}])[0],
    transformFromRange({header:true},{i:0,range:[0,0,0,3]}).cells.map(transformText)
  ]),[0,'1904-02-29',[1904,2,29],[31,60],'1904-02-29T00:00:00','Monthly',[30,59,90],['1904-01-01','1904-02-29','1904-03-01']]);
  await menu('Data','Date & region…');
  const system=p.getByLabel('Date system',{exact:true});
  assert.equal(await system.inputValue(),'1904');
  await system.selectOption('1900');
  await p.getByText(/back 1,462 days/).waitFor();
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-date-system.png'});
  await click('Recalculate');
  assert.equal((await visible())[2][1],'1900-02-29');
  assert.deepEqual(await run(()=>[numberAt(0,3),numberAt(3,3),numberAt(4,3)]),[60,1522,1462]);
  await press('Control+z');await check();
  const local=await run(()=>serializeBook());
  await go('J1');await p.keyboard.type('=YEAR(A4)');await press('Enter');
  assert.equal(await run(()=>valueAt(9,0)),'1904');
  await run(text=>loadBook(decodeBook(JSON.parse(text))),local);
  await check();
  const saved=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/MacDates.xlsx',saved);
  const packed=unzipSync(saved);
  assert.match(strFromU8(packed['xl/workbook.xml']),/<workbookPr[^>]*date1904="1"/);
  const xml=strFromU8(packed[path]);
  assert.match(xml,/<c r="A3"[^>]*><v>59<\/v>/);
  assert.match(xml,/<c r="D3"[^>]*><f[^>]*>DATEVALUE[^<]+<\/f><v>59<\/v>/);
  const reader=new ExcelJS.Workbook();await reader.xlsx.load(saved);
  assert.equal(reader.properties.date1904,true);
  assert.equal(reader.worksheets[0].getCell('H5').value.result,'29/02/2567');
  assert.equal(reader.worksheets[0].getCell('A3').value.toISOString().slice(0,10),'1904-02-29');
  await openFile('Reloaded.xlsx',saved);await p.waitForFunction(()=>book.name==='Reloaded');
  await check();
});
