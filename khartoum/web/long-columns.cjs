'use strict';
const fs=require('node:fs'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Full columns, row masks, fixed array coordinates and live Excel references',async({p,run,assert,exportFile,openFile,press})=>{
  await run(()=>{
    const rows=[
      ['Last order','=MAX((Orders!B:B<>"")*ROW(Orders!B:B))'],
      ['Last East','=MAX(IF(Orders!A:A="East",ROW(Orders!A:A),0))'],
      ['Row count','=MAX(ROW(Orders!B:B))'],
      ['Sum of row numbers','=SUM(ROW(Orders!B:B))'],
      ['Series total','=SUM(SEQUENCE(1000000,1,3,2))'],
      ['Last number','=INDEX(ROW(Orders!B:B),1048576)'],
      ['Median row position','=AVERAGE(ROW(Orders!B:B))'],
      ['Weighted total','=SUM(Orders!B:B*ROW(Orders!B:B))'],
      ['Selected range','=SUM(Orders!B1:CHOOSE(2,Orders!B2,Orders!B3))'],
      ['Selected block','=INDEX((Orders!A1:A3,Orders!B1:B3),{2;3},1,{1;2})'],
      [],
      ['East positions','=FILTER(ROW(Orders!A:A),Orders!A:A="East")'],
      [],[],[],
      ['Fixed array','=ROW()*100+COLUMN()'],
      [],[],
      ['Results','=IFERROR(Orders!B1:B3/(1-1),0)'],[],[],
      ['Short series','=SUM(IF(ROW(Orders!A:A)<=14,ROW(Orders!A:A),0))'],
      ['Row weights','=SUMPRODUCT(ROW(Orders!B:B),Orders!B:B)'],
      ['Quantity check','=SUMPRODUCT(Orders!B:B,Orders!B:B)'],
      ['Order labels','=TEXTJOIN({" · "," / "},TRUE,Orders!A:B)']
    ];
    const summary=sheet('Report',rows);
    summary.arrayTargets={B16:[3,2]};
    loadBook({name:'Log',index:0,sheets:[summary,sheet('Orders',[['East','5'],['West','10'],['East','2']])]});
  });
  const check=async added=>{
    const got=await run(()=>[1,2,3,4,5,6,7,8,9,10,11,12,13,14,16,17,19,20,21,22,23,24,25].map(i=>model.getCell(0,i,2)?.text??''));
    assert.deepEqual(got,[added?'307':'3',added?'307':'3','1048576','549756338176','1000002000000',
      '1048576','524288.5',added?'1259':'31','17','West','2','1','3',added?'307':'','1602','1702','0','0','0',
      '105',added?'1259':'31',added?'145':'129','East · 5 / West · 10 / East · 2'+(added?' / East · 4':'')]);
    assert.deepEqual(await run(()=>[model.getCell(0,16,4)?.text,model.getCell(0,17,3)?.text]),['1604','1703']);
  };
  await check(false);
  await run(()=>{switchTo(1);writeCells(()=>{set(0,306,'East');set(1,306,'4')})});
  await check(true);
  await press('Control+z');await check(false);
  await press('Control+y');await check(true);
  await run(()=>switchTo(0));
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/LongColumns.xlsx',bytes);
  const archive=unzipSync(bytes);
  const xml=strFromU8(archive['xl/worksheets/sheet1.xml']);
  assert(xml.includes('B16:D17')&&xml.includes('<v>549756338176</v>')&&xml.includes('SEQUENCE('));
  assert(xml.length<30000,'A summary should never materialize the virtual rows on export');
  await openFile('Reopened.xlsx',bytes);
  await p.waitForFunction(()=>book.name==='Reopened');
  await check(true);
  await run(()=>{switchTo(1);writeCells(()=>{set(0,306,'');set(1,306,'')})});
  await check(false);
});
