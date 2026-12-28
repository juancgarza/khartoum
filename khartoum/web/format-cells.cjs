'use strict';
const fs=require('node:fs');
const ExcelJS=require('exceljs');
const {unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Format Cells, orientation, borders, patterns, print and Excel styles',
async({p,run,go,press,menu,assert,exportFile,openFile})=>{
  const ui=p.getByRole('dialog',{name:'Format cells',exact:true});
  const shot=async name=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-forms-'+name+'.png'})};
  const field=name=>ui.getByLabel(name,{exact:true});
  const tab=name=>ui.getByRole('tab',{name,exact:true}).click();
  const apply=async()=>{await ui.locator('.primary').click();assert.equal(await ui.count(),0,await ui.count()?await ui.locator('.problem').textContent():'')};
  const open=async addr=>{await go(addr);await press('Control+1');await ui.waitFor()};
  await run(()=>{
    const s=sheet('At the track',[
      ['RACE DAY  /  GRANDSTAND','','','','TICKET OFFICE'],
      ['Stable','Admission','Food & drink','Boxes','Merchandise and souvenirs'],
      ['North','12345.67','0.85','42','12'],
      ['South','6789.45','0.72','32','9'],
      ['Total','=SUM(B3:B4)','=AVERAGE(C3:C4)','=SUM(D3:D4)','=SUM(E3:E4)']
    ]);
    s.widths={0:125,1:114,2:118,3:85,4:140};s.styles.C3={format:'percent'};s.styles.C4={format:'percent'};
    loadBook({name:'Layout',sheets:[s],index:0});
  });
  await open('A1:C1');
  await press('ArrowRight');
  assert.equal(await ui.getByRole('tab',{name:'Alignment'}).getAttribute('aria-selected'),'true');
  await field('Horizontal').selectOption('centerContinuous');
  await tab('Font');await field('Bold').check();await field('Font size').fill('16');
  await tab('Fill');await ui.getByRole('button',{name:'Background color #4c1921',exact:true}).click();
  await apply();
  assert.deepEqual(await run(()=>[cell(0,0).classList.contains('text-across'),valueAt(1,0),current().merges?.length||0]),[true,'',0]);
  await open('B2');await tab('Alignment');
  await field('Degrees').fill('45');
  await field('Horizontal').selectOption('center');
  await shot('angle');await apply();
  await go('C2');await menu('Format','Alignment…');
  await field('Degrees').fill('-40');await apply();
  await open('D2');await tab('Alignment');await field('Vertical text').check();
  assert.equal(await field('Degrees').isDisabled(),true);await apply();
  await open('E2');await tab('Alignment');await field('Wrap text').check();await field('Shrink to fit').check();
  assert.equal(await field('Wrap text').isChecked(),false);await apply();
  await open('A3:A4');await tab('Alignment');await field('Horizontal').selectOption('right');
  await field('Reading order').selectOption('rtl');await field('Indent').fill('1');await apply();
  const layout=()=>run(()=>({
    angles:[1,2,3].map(x=>styleAt(x,1).rotation),height:cell(1,1).offsetHeight,stack:cell(3,1).firstElementChild.style.writingMode,
    direction:cell(0,2).firstElementChild.dir,indent:styleAt(0,2).indent,shrink:parseFloat(cell(4,1).firstElementChild.style.fontSize)<13,
    across:styleAt(0,0).align
  }));
  const first=await layout();assert(first.height>70);
  assert.deepEqual(first,{angles:[45,-40,255],stack:'vertical-rl',height:first.height,direction:'rtl',indent:1,shrink:true,across:'centerContinuous'});
  assert(await run(()=>{const s=cell(3,1).firstElementChild;return s.scrollHeight<=s.clientHeight+1}),'Stacked heading clipped');
  await open('B3:B5');
  await field('Category').selectOption('currency');await field('Decimal places').fill('2');
  await shot('number');await apply();
  await open('A5:E5');
  await tab('Border');await field('Line style').selectOption('double');await field('Top').check();
  await ui.getByRole('button',{name:'Line color #ff5067',exact:true}).click();
  await tab('Font');await field('Bold').check();await field('Underline').selectOption('double');
  await tab('Fill');await ui.getByRole('button',{name:'Background color #4c1921',exact:true}).click();
  await field('Pattern').selectOption('lightUp');await ui.getByRole('button',{name:'Pattern color #941c36',exact:true}).click();
  await shot('pattern');await apply();
  await open('A2');await tab('Border');await field('Line style').selectOption('dashed');
  await field('Diagonal ↘').check();await field('Bottom').check();await shot('border');await apply();
  assert.equal(await p.locator('#cell-A2 .cell-lines line').count(),2);
  assert.equal(await p.locator('#cell-B5 .cell-lines line').count(),2);
  assert.equal(await run(()=>raw(1,4)),'=SUM(B3:B4)');
  await go('E5');await shot('grid');
  await run(()=>printDialog());
  assert.equal(await p.locator('.paper-cell.oriented').count(),3);
  await shot('paper');await p.getByRole('button',{name:'Close print preview'}).click();
  const saved=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Formats.xlsx',saved);
  const xml=strFromU8(unzipSync(saved)['xl/styles.xml']);
  assert.match(xml,/textRotation="130"/);assert.match(xml,/textRotation="255"/);
  const wb=new ExcelJS.Workbook();await wb.xlsx.load(saved);
  const s=wb.worksheets[0],cell=id=>s.getCell(id);
  assert.equal(cell('C1').alignment.horizontal,'centerContinuous');
  assert.deepEqual(['B2','C2','D2'].map(id=>cell(id).alignment.textRotation),[45,-40,'vertical']);
  assert.equal(cell('A3').alignment.readingOrder,'rtl');assert.equal(cell('A3').alignment.indent,1);
  assert.equal(cell('E2').alignment.shrinkToFit,true);
  assert.equal(cell('A2').border.diagonal.down,true);assert.equal(cell('A2').border.bottom.style,'dashed');
  assert.equal(cell('B5').border.top.style,'double');
  assert.equal(cell('B5').fill.pattern,'lightUp');assert.equal(cell('B5').font.underline,'double');
  assert.match(cell('B5').numFmt,/\$/);assert.match(cell('C3').numFmt,/%/);
  await openFile('Formats.xlsx',saved);await p.waitForFunction(()=>book.name==='Formats');
  assert.deepEqual(await layout(),first);
  assert.deepEqual(await run(()=>[styleAt(1,4).fillPattern,styleAt(1,4).patternColor.toLowerCase(),styleAt(0,1).edges.diagonal.down]),['lightUp','#941c36',true]);
  await open('B3:C3');await tab('Alignment');await field('Indent').fill('2');await apply();
  assert.deepEqual(await run(()=>[styleAt(1,2).format,styleAt(2,2).format]),['currency','percent']);
  await press('Control+z');
  assert.equal(await run(()=>styleAt(1,2).indent||0),0);
  await go('B5');await press('Control+5');assert.equal(await run(()=>styleAt(1,4).strike),true);
  await press('Control+Shift+5');assert.equal(await run(()=>decimalFormat(styleAt(1,4))),'0%');
  await p.setViewportSize({width:375,height:744});
  await open('D3');
  for(const name of ['Number','Font','Alignment','Border','Fill','Protection']){
    await tab(name);
    assert(await ui.evaluate(el=>el.scrollWidth<=el.clientWidth+2),name+' overflowed on mobile');
  }
  await field('Locked').uncheck();await field('Hide formula').check();await shot('small');await apply();
  assert.deepEqual(await run(()=>[styleAt(3,2).locked,styleAt(3,2).hideFormula]),[false,true]);
});
