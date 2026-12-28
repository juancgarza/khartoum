'use strict';
const fs=require('node:fs'),path=require('node:path');
const {unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Array measures, filtered summaries, sheet widths and Excel spill metadata',
async({p,run,assert,go,menu,click,press,exportFile,openFile})=>{
  await run(()=>{
    const orders=sheet('Orders',[['Screen','Seats','Ticket'],['East','4','A-12'],['West','8','B-56'],['East','6','A-78']]);
    const report=sheet('Report',[
      ['Filtered','Average','Total'],
      ['Seats','=SUBTOTAL({1,9},Sales[Seats])'],
      ['Max, min','=AGGREGATE({4,5},0,Sales[Seats])'],
      ['Rank','=RANK.EQ(Sales[Seats],Sales[Seats])','','=REGEXEXTRACT(Sales[Ticket],"[0-9]+")'],
      [],[],['Numbers','=REGEXEXTRACT("show 07 take 42","[0-9]+",1)'],
      ['Forecast','=FORECAST.LINEAR({1,2,3},{4,6},{1,2})'],
      ['Location','=CELL({"row","col"},D2)'],
      ['Default','=CELL("width",F1)'],
      ['Custom','=CELL("width",A1)'],
      ['Roman','=ROMAN(499,{0,4})'],
      ['Escaped','=VALUETOTEXT({"Item",2},1)'],
      ['Criteria','=SUMIFS(Sales[Seats],Sales[Screen],{"East","West"})']
    ]);
    report.excelGrid={defaultColWidth:10.6640625};report.widths={0:180};
    loadBook({name:'Tickets',index:0,sheets:[orders,report]});
    createTable([0,0,2,3],'Sales');
  });
  const values=range=>run(range=>{
    const out=[];
    areaRange(rangeOf(range),(x,y)=>out.push(model.getCell(1,y+1,x+1)?.text));
    return out;
  },range);
  const unfiltered=async()=>assert.deepEqual(await values('B2:C3'),['6','18','8','4']);
  const details=async()=>{
    assert.deepEqual(await values('B4:B6'),['3','1','2']);
    assert.deepEqual(await values('D4:D6'),['12','56','78']);
    assert.deepEqual(await values('B7:C7'),['07','42']);
    assert.deepEqual(await values('B8:D8'),['4','6','8']);
    assert.deepEqual(await values('B9:C14'),['2','4','10','TRUE','20','FALSE','CDXCIX','ID','"Item"','2','10','8']);
  };
  await unfiltered();await details();
  await p.click('#cell-A1 .table-button');
  await click('Clear');await p.locator('.filter-list label',{hasText:'East'}).click();await click('Apply');
  const filtered=async()=>assert.deepEqual(await values('B2:C3'),['5','10','6','4']);
  await filtered();await details();
  const bytes=await exportFile('Excel workbook (.xlsx)');
  const parts=unzipSync(bytes),report=strFromU8(parts['xl/worksheets/sheet2.xml']);
  assert(parts['xl/metadata.xml']);assert(report.includes('defaultColWidth="10.6640625"'));
  assert(report.includes('_xlfn.REGEXEXTRACT('));assert(report.includes('_xlfn.RANK.EQ('));
  for(const area of ['B2:C2','B3:C3','B4:B6','D4:D6','B7:C7','B8:D8','B9:C9','B10:C10','B11:C11','B12:C12','B13:C13','B14:C14'])
    assert(report.includes('t="array" ref="'+area+'"'),area);
  if(process.env.AUDIT_OUT)fs.writeFileSync(path.join(process.env.AUDIT_OUT,'ArrayMetrics.xlsx'),bytes);
  await openFile('Reopened.xlsx',bytes);await p.waitForFunction(()=>book.name==='Reopened');
  await filtered();await details();
  await go('Orders!B4');await p.keyboard.type('12');await press('Enter');
  assert.deepEqual(await values('B2:C3'),['8','16','12','4']);
  assert.deepEqual(await values('B4:B6'),['3','2','1']);
  await press('Control+z');await filtered();await details();
  await menu('Data','Clear filters (1)');await unfiltered();
},{offline:true});
