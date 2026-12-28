'use strict';
const fs=require('node:fs'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('R1C1 entry, mixed references, cross-sheet pointing, formula view and file settings',
async({run,p,menu,go,press,assert,exportFile,openFile})=>{
  await run(()=>loadBook({name:'Rates',index:0,sheets:[
    sheet('Projection',[['Stock','Lots','Rate','Total','Formula'],['North','20','3','=B2*C2','=FORMULATEXT(D2)'],
      ['South','12','2'],['West','30','5'],['East','4','3']]),sheet("Q1's costs",[['50'],['40'],['10']])
  ]}));
  await go('D2');
  const bar=()=>p.inputValue('#formula'),address=()=>p.inputValue('#address');
  const type=async text=>{await p.keyboard.type(text);await press('Enter')};
  await menu('View','Use R1C1 references');
  assert.equal(await address(),'R2C4');
  assert.equal(await bar(),'=RC[-2]*RC[-1]');
  assert.equal(await run(()=>valueAt(4,1)),'=RC[-2]*RC[-1]');
  assert.equal(await p.locator('th[data-x="3"]').first().textContent(),'4');
  await go('R[1]C');assert.equal(await address(),'R3C4');
  await p.keyboard.type('=RC[-2]');
  for(const s of ['=R3C2','=R3C[-2]','=RC2','=RC[-2]']){
    await press('F4');assert.equal(await bar(),s);
  }
  await type('*RC[-1]');
  assert.deepEqual(await run(()=>[raw(3,2),valueAt(3,2)]),['=B3*C3','24']);
  await go('R4C4:R5C4');await p.keyboard.type('=RC[-2]*R2C[-1]');await press('Control+Enter');
  assert.deepEqual(await run(()=>[raw(3,3),raw(3,4),valueAt(3,4)]),['=B4*C$2','=B5*C$2','12']);
  await go('R2C5');await press('F2');assert.equal(await bar(),'=FORMULATEXT(RC[-1])');await press('Escape');
  await go('R4C5');await p.keyboard.type('=SUM(');
  await p.click('#tabs button:nth-child(2)');
  await p.locator('#cell-A1').dragTo(p.locator('#cell-A3'));
  assert.equal(await bar(),"=SUM('Q1''s costs'!R[-3]C[-4]:R[-1]C[-4]");
  assert.equal(await p.locator('td.reference').count(),3);
  await type(')');
  assert.equal(await run(()=>valueAt(4,3)),'100');
  await go('R6C3');await type('=SUM(R[-4]C:R[-1]C)');
  assert.equal(await run(()=>valueAt(2,5)),'13');
  await go('R6C5');await type('=SUM(C[-3])');
  assert.equal(await run(()=>valueAt(4,5)),'66');
  await go('R7C2');await type('=ROW(R1C1)+COLUMN(R1C4)');
  assert.equal(await run(()=>valueAt(1,6)),'5');
  await go('R3C5');await run(()=>pasteExternal('=RC[-1]+R2C2\t=RC[-1]*2'));
  assert.deepEqual(await run(()=>[raw(4,2),raw(5,2),valueAt(5,2)]),['=D3+$B$2','=E3*2','88']);
  await go('R2C1,R2C3');assert.equal(await address(),'R2C1,R2C3');
  await go('R2C4');await menu('View','Show formulas');
  assert.equal(await p.locator('#cell-D2').textContent(),'=RC[-2]*RC[-1]');
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-references.png'});
  await menu('View','Show results');
  await press('Control+g');
  const dialog=p.locator('.go-dialog');
  assert.equal(await dialog.getByLabel('Reference').inputValue(),'R2C4');
  await dialog.getByLabel('Reference').fill('R[2]C[-1]');await press('Enter');
  assert.equal(await address(),'R4C3');
  const bytes=await exportFile('Excel workbook (.xlsx)'),zip=unzipSync(bytes);
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/R1C1.xlsx',bytes);
  assert.match(strFromU8(zip['xl/workbook.xml']),/refMode="R1C1"/);
  assert.match(strFromU8(zip['xl/worksheets/sheet1.xml']),/<f[^>]*>B4\*C\$2<\/f>/);
  await openFile('View.xlsx',bytes);await p.waitForFunction(()=>book.name==='View');
  await go('R4C4');assert.equal(await bar(),'=RC[-2]*R2C[-1]');
  assert.equal(await run(()=>valueAt(4,1)),'=RC[-2]*RC[-1]');
  await go('R2:R3');
  assert.equal(await run(()=>{const [x,y,r,d]=rect();return x===0&&y===1&&d===2&&r>=4}),true);
  await go('C2');assert.equal(await run(()=>{const [x,y,r,d]=rect();return x===1&&r===1&&y===0&&d>=4}),true);
  await go('R4C4');
  await p.locator('button[aria-label="View"]').click();
  await p.getByRole('button',{name:'Use A1 references',exact:true}).click();
  assert.equal(await address(),'D4');assert.equal(await bar(),'=B4*C$2');
  assert.equal(await run(()=>valueAt(4,1)),'=B2*C2');
  await press('Control+z');assert.equal(await address(),'R4C4');
  await press('Control+y');assert.equal(await address(),'D4');
  await go('B:C');assert.equal(await run(()=>{const [x,y,r,d]=rect();return x===1&&r===2&&y===0&&d>=4}),true);
  await go("'Q1''s costs'!2:3");assert.equal(await run(()=>current().name),"Q1's costs");
  assert.equal(await run(()=>{const [x,y,r,d]=rect();return x===0&&y===1&&d===2}),true);
});
