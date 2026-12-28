'use strict';
const fs=require('node:fs'),path=require('node:path');
const {strFromU8,unzipSync}=require('fflate');
require('./harness.cjs')('Sheet list summaries, stable sorts, Unicode matching and Excel reload',
async({p,run,assert,go,press,exportFile,openFile})=>{
  await run(()=>{
    const source=(label,a,b,c)=>sheet(label,[
      ['Screen','Seats'],['East',String(a)],['West',String(b)],['East',String(c)]]);
    const prefix='INDIRECT("\'"&SUBSTITUTE(A2:A4,"\'","\'\'")&"\'!';
    const labels=prefix+'A2:A4")',numbers=prefix+'B2:B4")';
    const report=sheet('Attendance',[
      ['Sheets','East','West','Shows over 4','Seats'],
      ['North End','=SUMIF('+labels+',{"East","West"},'+numbers+')',
        '','=COUNTIFS('+numbers+',">4")','=SUBTOTAL(9,'+numbers+')'],
      ["King's Road"],['Station'],
      ['Total','=SUM(B2#)','','=SUM(D2#)','=SUM(E2#)'],
      [],['Customer','Seats','','Customer','Seats','','Unique'],
      ['Straße','4','','=SORT(A8:B11,{1,2},{1,-1})','','','=UNIQUE(A8:A11)'],
      ['STRASSE','8'],['É','6'],['é','9'],
      [],['Lookup','=XLOOKUP("strasse",A8:A11,B8:B11)'],
      ['Original','=EXACT(A10,A11)'],
      ['Key count','=COUNTIF(A8:A11,"é")']
    ]);
    loadBook({name:'Attendance',index:0,sheets:[report,source('North End',1,3,5),
      source("King's Road",3,4,7),source('Station',2,5,6)]});
  });
  const values=address=>run(area=>{
    const out=[];areaRange(rangeOf(area),(x,y)=>out.push(model.getCell(0,y+1,x+1)?.text));
    return out;
  },address);
  const inspect=async()=>{
    assert.deepEqual(await values('B2:E4'),['6','3','1','9','10','4','1','14','8','5','2','13']);
    assert.deepEqual(await values('B5:E5'),['36',undefined,'4','36']);
    assert.deepEqual(await values('D8:E11'),['é','9','É','6','STRASSE','8','Straße','4']);
    assert.deepEqual(await values('G8:G9'),['Straße','É']);
    assert.deepEqual(await values('B13:B15'),['4','FALSE','2']);
  };
  await inspect();
  await go('A3');await p.keyboard.type('Closed');await press('Enter');
  assert.deepEqual(await values('B3:E3'),['#REF!','#REF!','#REF!','#REF!']);
  await press('Control+z');await inspect();
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(path.join(process.env.AUDIT_OUT,'Attendance.xlsx'),bytes);
  const report=strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  for(const field of ['B2:C4','D2:D4','E2:E4','D8:E11','G8:G9'])assert(report.includes('ref="'+field+'"'),field);
  assert(report.includes('_xlfn._xlws.SORT('));assert(report.includes('INDIRECT('));
  await openFile('Reopened.xlsx',bytes);await p.waitForFunction(()=>book.name==='Reopened');await inspect();
  await go("'King''s Road'!B2");await p.keyboard.type('11');await press('Enter');
  assert.deepEqual(await values('B3:E3'),['18','4','2','22']);
  assert.deepEqual(await values('D5:E5'),['5','44']);
  await press('Control+z');await inspect();
},{offline:true});
