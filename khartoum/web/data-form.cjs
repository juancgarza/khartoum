'use strict';
const fs=require('node:fs'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Data form search, record previews, validation, table totals and Excel files',
async({run,p,menu,go,press,assert,exportFile,openFile})=>{
  const dialog=p.getByRole('dialog',{name:'Data form',exact:true});
  const field=name=>dialog.getByLabel(name,{exact:true});
  const button=name=>dialog.getByRole('button',{name,exact:true});
  const click=label=>button(label).click();
  const error=()=>dialog.getByRole('alert').textContent();
  const write=async values=>{for(const [key,value] of Object.entries(values))await field(key).fill(value)};
  const shot=async label=>{if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:process.env.AUDIT_OUT+'/'+label+'.png'})};
  const preview=()=>dialog.getByText('Calculated fields show a preview.',{exact:true}).waitFor({timeout:5000});
  const report=()=>run(()=>[model.getCell(1,1,1)?.text,model.getCell(1,1,2)?.text,model.getCell(1,1,3)?.text]);
  const snapshot=()=>run(()=>[serializeBook(),undo.length]);
  await run(()=>{
    const sales=sheet('Box Office',[
      ['Show','Customer','Performance','Section','Sold','Unit price','Ticket total','Paid'],
      ['Matinee','Davis','59','Balcony','4','18','=[@Sold]*[@[Unit price]]','TRUE'],
      ['Evening','Morgan','60','Gallery','2','24','=[@Sold]*[@[Unit price]]','FALSE'],
      ['Matinee','Davila','61','Gallery','6','24','=[@Sold]*[@[Unit price]]','TRUE'],
      ['Night','Smith','62','Balcony','1','18','=[@Sold]*[@[Unit price]]','FALSE']
    ]);
    sales.widths={0:132,1:130,2:150,3:130,4:82,5:124,6:145,7:82};sales.freezeRows=1;
    for(let y=1;y<=4;y++){
      sales.styles[ref(2,y)]={format:'date'};
      sales.styles[ref(5,y)]={format:'currency'};
      sales.styles[ref(6,y)]={format:'currency',bold:true};
      sales.styles[ref(7,y)]={checkbox:true};
    }
    sales.validations=[
      {range:[3,1,3,4],kind:'list',options:['Balcony','Gallery'],allowBlank:false},
      {range:[4,1,4,4],kind:'whole',op:'between',first:1,second:12,allowBlank:false,message:'Use 1 to 12 seats.'}
    ];
    put(sales,0,8,'Other list');put(sales,1,8,'Keep this');put(sales,10,3,'Side note');
    loadBook({name:'Tickets',date1904:true,index:0,sheets:[sales,
      sheet('Report',[['=SUM(Orders[Ticket total])','=ROWS(Orders[Sold])',"='Box Office'!B9"]])
    ]});
    const table=createTable([0,0,7,4],'Orders');
    change(()=>{table.columns[0].label='Revenue';table.columns[6].total='sum';toggleTableTotals(table,true)});
  });
  assert.deepEqual(await report(),['282','4','Keep this']);
  await go('E3');const before=await snapshot();
  await menu('Data','Data form…');await dialog.waitFor();
  assert.equal(await field('Customer').inputValue(),'Morgan');
  assert.equal(await field('Performance').inputValue(),'1904-03-01');
  assert.equal(await field('Ticket total').isEditable(),false);
  assert.equal(await field('Paid').isChecked(),false);
  assert.equal(await run(()=>document.activeElement.getAttribute('aria-label')),'Sold');
  await press('PageUp');assert.equal(await field('Performance').inputValue(),'1904-02-29');
  await press('PageDown');assert.equal(await field('Customer').inputValue(),'Morgan');
  await shot('form73record');
  await write({Sold:'5'});await preview();
  assert.match(await field('Ticket total').inputValue(),/120/);
  assert.deepEqual(await snapshot(),before);
  await shot('form73preview');await click('Restore');
  assert.equal(await field('Sold').inputValue(),'2');
  assert.deepEqual(await snapshot(),before);
  await click('Criteria');await write({Customer:'Dav*','Ticket total':'>=100'});
  await shot('form73search');await click('Find Next');
  assert.equal(await field('Customer').inputValue(),'Davila');
  assert.equal(await field('Record number').getAttribute('max'),'1');
  assert.deepEqual(await snapshot(),before);
  await click('Criteria');await write({Customer:'No such record'});await press('Enter');
  assert.match(await error(),/No visible records/);
  await click('Clear criteria');assert.equal(await field('Record number').getAttribute('max'),'4');
  await write({Sold:'14'});await press('Enter');
  assert.match(await error(),/1 to 12/);assert.deepEqual(await snapshot(),before);
  await write({Sold:'7'});await press('Enter');
  assert.deepEqual(await report(),['306','4','Keep this']);
  assert.equal((await snapshot())[1],before[1]+1);
  await click('New');
  await write({Show:'Late show',Customer:'Davison',Performance:'1904-03-04',Section:'Gallery',Sold:'15','Unit price':'20'});
  await field('Paid').check();await preview();assert.match(await field('Ticket total').inputValue(),/300/);
  const saved=await snapshot();
  await click('Add record');assert.match(await error(),/1 to 12/);
  assert.deepEqual(await snapshot(),saved);
  await write({Sold:'3'});await preview();await shot('form73new');await click('Add record');
  assert.deepEqual(await report(),['366','5','Keep this']);
  assert.equal(await field('Sold').inputValue(),'');await click('Back');
  assert.equal(await field('Customer').inputValue(),'Davison');
  assert.deepEqual(await run(()=>[raw(6,5),valueAt(6,6),raw(7,5),numberAt(2,5)]),['=[@Sold]*[@[Unit price]]','366','TRUE',63]);
  await click('Find Prev');assert.equal(await field('Customer').inputValue(),'Smith');
  await click('Delete');const confirm=p.getByRole('dialog',{name:'Delete this record?'});
  await confirm.getByRole('button',{name:'Cancel'}).click();assert.equal(await field('Customer').inputValue(),'Smith');
  await click('Delete');await confirm.getByRole('button',{name:'Delete record'}).click();
  assert.deepEqual(await report(),['348','4','Keep this']);
  assert.deepEqual(await run(()=>[raw(1,4),raw(0,8),raw(10,3),valueAt(6,5)]),['Davison','Other list','Side note','348']);
  await click('Close');await press('Control+z');assert.deepEqual(await report(),['366','5','Keep this']);
  await press('Control+y');assert.deepEqual(await report(),['348','4','Keep this']);
  const bytes=await exportFile('Excel workbook (.xlsx)');
  const xml=strFromU8(unzipSync(bytes)['xl/tables/table1.xml']);
  assert.match(xml,/ref="A1:H6"/);assert.match(xml,/calculatedColumnFormula/);assert.match(xml,/totalsRowFunction="sum"/);
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Records.xlsx',bytes);
  await openFile('Reopened.xlsx',bytes);await p.waitForFunction(()=>book.name==='Reopened');
  assert.deepEqual(await report(),['348','4','Keep this']);
  await go('A5');await menu('Data','Data form…');
  assert.equal(await field('Customer').inputValue(),'Davison');
  assert.equal(await field('Performance').inputValue(),'1904-03-04');
  assert.equal(await field('Paid').isChecked(),true);
  await write({Sold:'5'});await click('Save record');
  assert.deepEqual(await report(),['388','4','Keep this']);
  await click('Close');
});
