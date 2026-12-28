'use strict';
const fs=require('node:fs'),path=require('node:path'),ExcelJS=require('exceljs');
const {unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Custom format sections, elapsed and calendar fields, scoped colors, preview, sort and Excel',
async({p,run,assert,press,go})=>{
  const mask='[Blue]0.00;[Red](0.00);[Color10]"None";[Magenta]"ID-"@';
  const shot=async caption=>{
    if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:process.env.AUDIT_OUT+'/formats-'+caption+'.png'});
  };
  const ui=p.getByRole('dialog',{name:'Format cells',exact:true});
  const sample=ui.locator('.sample-cell'),code=ui.getByLabel('Format code',{exact:true});
  const open=async address=>{
    await go(address);await press('Control+1');await ui.waitFor({timeout:5000});
  };
  const inspect=async address=>p.locator('#cell-'+address).evaluate(c=>[c.textContent,c.style.color]);
  const read=address=>run(a=>{const [x,y]=position(a);return [valueAt(x,y),raw(x,y),styleAt(x,y).numFmt]},address);
  await run(mask=>{
    document.documentElement.dataset.theme='paper';
    const s=sheet('Postings',[
      ['Line','In the ledger','Mask as text','TEXT result'],
      ['Deposit','31.2345',mask,'=TEXT(B2,C2)'],
      ['Refund','-2.005',mask,'=TEXT(B3,C3)'],
      ['Zero','0',mask,'=TEXT(B4,C4)'],
      ['Ticket',"'$&","0;0;0;\"ID-\"@",'=TEXT(B5,C5)'],
      ['Time','3.14159','[h]:mm:ss','=TEXT(B6,C6)'],
      ['Day','45000','[$-409]mmmm d, yyyy','=TEXT(B7,C7)'],
      ['Blank'],
      ['Stored amount','1234.56',';;;','=TEXT(B9,C9)'],
      ['Local month','1','mmmm','=TEXT(B10,C10)'],
      ['Tag',"'=1+2",'0;0;0;"Code "@','=TEXT(B11,C11)']
    ]);
    s.widths={0:147,1:182,2:485,3:194};
    for(const r of [2,3,4,5,6,7,9,10,11])s.styles['B'+r]={numFmt:r===5?mask:s.rows[r-1][2]};
    const indexedColors=defaultIndexedColors.slice();indexedColors[17]='8F3A77';indexedColors[10]='008800';
    loadBook({name:'Number formats',index:0,sheets:[s],indexedColors,calendarLanguage:'es'});
  },mask);
  const original=await run(()=>serializeBook());
  assert.deepEqual(await inspect('B2'),['31.23','rgb(0, 0, 255)']);
  assert.deepEqual(await inspect('B3'),['(2.01)','rgb(255, 0, 0)']);
  assert.deepEqual(await inspect('B4'),['None','rgb(143, 58, 119)']);
  assert.deepEqual(await inspect('B5'),['ID-$&','rgb(255, 0, 255)']);
  assert.equal((await inspect('B6'))[0],'75:23:53');
  assert.equal((await inspect('B7'))[0],'March 15, 2023');
  assert.equal((await inspect('B8'))[0],'');
  assert.equal((await inspect('B9'))[0],'');
  assert.equal((await inspect('B10'))[0],'enero');
  assert.equal((await inspect('B11'))[0],'Code =1+2');
  assert.equal((await read('B9'))[0],'1234.56');
  assert.equal((await read('B2'))[0],'31.2345');
  for(const r of [2,3,4,5,6,7,9,10,11])assert.equal((await inspect('B'+r))[0],(await inspect('D'+r))[0],'row '+r);
  await shot('ledger');
  await open('B3');assert.equal(await sample.innerText(),'(2.01)');
  assert.equal(await sample.evaluate(s=>s.style.color),'rgb(255, 0, 0)');
  await code.fill('0.0;[Blue]0.0');assert.equal(await sample.innerText(),'2.0');
  assert.equal(await sample.evaluate(s=>s.style.color),'rgb(0, 0, 255)');
  await ui.locator('.primary').click();assert.equal((await inspect('B3'))[0],'2.0');
  await press('Control+z');assert.equal(await run(()=>serializeBook()),original);
  await open('B5');assert.equal(await sample.innerText(),'ID-$&');
  await code.fill(';;;');assert.match(await ui.locator('.sample-detail').innerText(),/Hidden by this format/);
  await shot('hidden');await ui.locator('.primary').click();assert.equal((await inspect('B5'))[0],'');
  assert.equal((await read('B5'))[0],'$&');
  await press('Control+z');assert.equal(await run(()=>serializeBook()),original);
  const red=()=>run(()=>[1,2,3,4].filter(filterPredicate(model,current(),book.index,[1,2,3,4],
    {x:1,op:'fontColor',color:'#ff0000'})));
  assert.deepEqual(await red(),[2]);
  await run(()=>applySortState(current(),makeSortState([0,1,3,4],[{x:1,by:'fontColor',order:1,color:'#ff0000'}])));
  assert.equal((await read('A2'))[0],'Refund');assert.deepEqual(await red(),[1]);
  await press('Control+z');assert.equal(await run(()=>serializeBook()),original);
  await run(()=>change(()=>{
    current().rules=[{range:[1,2,1,2],rule:{type:'CellIs',operator:'LessThan',formula:'0',format:{font:{color:'#776655'}}}}];
  }));
  assert.deepEqual(await inspect('B3'),['(2.01)','rgb(119, 102, 85)']);assert.deepEqual(await red(),[]);
  await press('Control+z');assert.deepEqual(await red(),[2]);
  await run(()=>{
    book.calendarLanguage='fr';render();
  });
  assert.equal((await inspect('B10'))[0],'janvier');
  await run(()=>{book.calendarLanguage='es';render()});
  const bytes=Buffer.from(await run(()=>toBase64(excelBytes())),'base64');
  if(process.env.AUDIT_OUT)fs.writeFileSync(path.join(process.env.AUDIT_OUT,'NumberFormats.xlsx'),bytes);
  const parts=unzipSync(new Uint8Array(bytes));
  assert.match(strFromU8(parts['xl/styles.xml']),/<rgbColor rgb="FF8F3A77"/);
  const other=new ExcelJS.Workbook();await other.xlsx.load(bytes);
  const sheet=other.worksheets[0];
  assert.equal(sheet.getCell('B2').value,31.2345);assert.equal(sheet.getCell('B2').numFmt,mask);
  assert.equal(sheet.getCell('B3').value,-2.005);assert.equal(sheet.getCell('B3').numFmt,mask);
  assert.equal(sheet.getCell('B5').value,'$&');assert.equal(sheet.getCell('B9').value,1234.56);
  assert.equal(sheet.getCell('B11').value,'=1+2');
  await run(text=>loadBook(fromExcel(fromBase64(text),'Reopened')),bytes.toString('base64'));
  assert.deepEqual(await inspect('B3'),['(2.01)','rgb(255, 0, 0)']);
  assert.deepEqual(await inspect('B4'),['None','rgb(143, 58, 119)']);
  assert.deepEqual(await inspect('B5'),['ID-$&','rgb(255, 0, 255)']);
  assert.deepEqual(await red(),[2]);
  assert.deepEqual(await run(()=>[worksheetNumber('yyyy-mm-dd',1,false),worksheetNumber('yyyy-mm-dd',1,true),
    worksheetNumber('0.00',1.005),worksheetNumber('000',1),worksheetNumber(';;;',1)]),
    ['1900-01-01','1904-01-02','1.01','001','']);
  assert(await run(()=>{try{validateWorkbook({...book,indexedColors:['untrusted']})}catch{return true}return false}));
},{offline:true});
