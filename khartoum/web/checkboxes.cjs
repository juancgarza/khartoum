'use strict';
const fs=require('node:fs'),{zipSync,unzipSync,strFromU8,strToU8}=require('fflate');
require('./harness.cjs')('Boolean cell controls, table defaults, selection and feature bags',
async({p,run,assert,menu,go,press,openFile,exportFile})=>{
  await run(()=>{
    const s=sheet('Dispatch',[['Order','Sent','Pending','Remaining','Priority'],
      ['101','','=NOT(B2)','=COUNTIF(B2:B5,FALSE)','TRUE'],
      ['102','','=NOT(B3)'],['103','','=NOT(B4)'],['104','','=NOT(B5)']]);
    s.widths={0:130,1:110,2:110,3:144,4:105};
    s.validations=[{range:[4,1,4,4],kind:'list',options:['TRUE','FALSE']}];
    loadBook({name:'Dispatch',index:0,sheets:[s]});createTable([0,0,1,4],'Orders');
  });
  const state=()=>run(()=>[...seq(4).map(i=>raw(1,i+1)),valueAt(3,1)]);
  const boxes=(a,b)=>[a,a,a,a,String(b)];
  const off=boxes('FALSE',4),on=boxes('TRUE',0);
  await go('B2:B5');await menu('Insert','Checkbox');
  assert.deepEqual(await state(),off);
  await press('Space');assert.deepEqual(await state(),on);
  await press('Delete');assert.deepEqual(await state(),off);
  await press('Delete');assert.deepEqual(await state(),['','','','','0']);
  assert.equal(await p.locator('input.cell-check').count(),0);
  await press('Control+z');assert.deepEqual(await state(),off);
  await press('Control+z');assert.deepEqual(await state(),on);
  await press('Control+z');assert.deepEqual(await state(),off);
  await go('C2:C5');await menu('Insert','Checkbox');
  const input=addr=>p.locator('#cell-'+addr+' .cell-check');
  assert(await input('C2').isChecked());assert(await input('C2').isDisabled());
  await press('Space');assert.equal(await run(()=>raw(2,1)),'=NOT(B2)');
  await input('B2').click();assert.equal(await input('C2').isChecked(),false);
  await go('B2:B5');await press('Space');assert.deepEqual(await state(),on);
  await press('Control+z');await go('B2');
  await run(()=>clearFormatting());
  assert.equal(await input('B2').count(),0);assert.equal(await run(()=>valueAt(1,1)),'TRUE');
  await press('Control+z');
  await run(()=>addTableRow(current().tables[0]));
  assert.equal(await run(()=>raw(1,5)),'FALSE');assert(await input('B6').isVisible());
  await run(()=>{writeCells(()=>set(0,5,'105'));$('toast').hidden=true});
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-checks.png'});
  const file=await exportFile('Excel workbook (.xlsx)');
  const parts=unzipSync(file),bag='xl/featurePropertyBag/featurePropertyBag.xml';
  assert.match(strFromU8(parts[bag]),/XFControls/);
  assert.match(strFromU8(parts['xl/tables/table1.xml']),/dataDxfId=/);
  assert.match(strFromU8(parts['xl/styles.xml']),/xfComplement i="0"/);
  assert.match(strFromU8(parts['xl/styles.xml']),/DXFComplement i="0"/);
  assert.match(strFromU8(parts['xl/worksheets/sheet1.xml']),/r="B2"[^>]*t="b"/);
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Checklist.xlsx',file);
  const reopen=async(name,bytes)=>{
    await openFile(name+'.xlsx',bytes);await p.waitForFunction(name=>book.name===name,name);
    assert.equal(await p.locator('.cell-check').count(),9);
    assert.equal(await run(()=>validationAt(4,1).kind),'list');
    assert.equal(await run(()=>raw(2,1)),'=NOT(B2)');assert(await input('C2').isDisabled());
    assert.equal(await run(()=>valueAt(3,1)),'3');
  };
  await reopen('Reopened',file);
  // A property bag table can contain unrelated controls before a checkbox.
  // Shift the mapper index as well as all member IDs to exercise both lookups.
  parts[bag]=strToU8(strFromU8(parts[bag]).replace('<bag type="Checkbox"','<bag type="Unknown"/><bag type="Checkbox"')
    .replace(/(<bagId[^>]*>)(\d+)(<\/bagId>)/g,(_,a,n,b)=>a+(+n+1)+b)
    .replace(/<bagId>3<\/bagId>/g,'<bagId>0</bagId><bagId>3</bagId>'));
  parts['xl/styles.xml']=strToU8(strFromU8(parts['xl/styles.xml']).replace(/Complement i="0"/g,'Complement i="1"'));
  await reopen('Remapped',Buffer.from(zipSync(parts)));
  await p.setViewportSize({width:390,height:844});await input('B3').click();
  assert.equal(await run(()=>valueAt(3,1)),'2');
  await run(()=>{current().protection={sheet:true};render()});
  assert(await input('B3').isDisabled());
  await go('B3');await press('Space');assert.equal(await run(()=>valueAt(3,1)),'2');
});
