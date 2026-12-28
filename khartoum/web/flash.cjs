'use strict';
const fs=require('node:fs');
require('./harness.cjs')('Blood Flash Fill, live example preview, masked text, conflicting examples and undo',
async({p,assert,run,go,menu,press,exportFile,openFile})=>{
  await run(()=>{
    const s=sheet('Members',[
      ['First name','Last name','Email'],
      ['Ada','Lovelace','a.lovelace@team.test'],
      ['Grace','Hopper',''],
      ['José','García'],
      ['Yoko','Kanno','=LOWER(A5)&"."&LOWER(B5)&"@team.test"'],
      ['Claude','Shannon'],
      ['Irene','Curie'],
      ['Ana','Soler'],
      ['Alan','Turing'],
      ['Tim','Berners-Lee'],
      ['Celia','Cruz'],
      ['Simone','Weil'],
      ['Niels','Bohr']
    ]);
    s.hiddenRows=[5];s.widths={0:160,1:160,2:250};
    for(let i=0;i<3;i++)s.styles[ref(i,0)]={bold:true};
    const names=sheet('Riders',[['Full name','Name'],['Ada Lovelace'],['Grace Brewster Hopper'],['李 星'],['José Luis García']]);
    const prices=sheet('Text',[
      ['Code','Digits','Clean'],['ID-0004',''],['ID-1533'],['ID-0059'],['ID-0000']
    ]);
    loadBook({name:'Entries',index:0,sheets:[s,names,prices]});
  });
  const panel=p.locator('.flash-dialog'),ok=panel.locator('.primary'),status=panel.locator('.flash-status');
  const field=name=>panel.getByLabel(name,{exact:true});
  const example=addr=>field('Example for '+addr);
  const ready=async()=>{
    await p.waitForFunction(()=>document.querySelector('.flash-dialog .primary:enabled')||document.querySelector('.flash-dialog .problem')?.textContent);
    assert.equal(await panel.locator('.problem').textContent(),'');
  };
  const filled=x=>run(x=>seq(current().rows.length).map(y=>valueAt(x,y)),x);
  await go('C3');await press('Control+e');await ready();
  assert.equal(await field('Source range').inputValue(),'A1:B13');
  assert.equal(await field('Destination column').inputValue(),'C');
  assert.equal(await field('Header row').isChecked(),true);
  assert.equal(await example('C4').getAttribute('placeholder'),'j.garcía@team.test');
  assert.equal(await example('C5').count(),0);
  assert.equal(await example('C6').count(),0);
  assert.match(await status.textContent(),/9 cells to fill/);
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-flash.png'});
  await p.setViewportSize({width:390,height:844});
  assert.ok(await panel.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-flash-mobile.png'});
  await p.setViewportSize({width:1320,height:884});
  await panel.getByText('Next',{exact:true}).click();
  assert.equal(await example('C13').getAttribute('placeholder'),'n.bohr@team.test');
  await ok.click();
  const first=await filled(2);
  assert.deepEqual(first.slice(0,7),['Email','a.lovelace@team.test','g.hopper@team.test','j.garcía@team.test','yoko.kanno@team.test','','i.curie@team.test']);
  assert.equal(first[9],'t.berners-lee@team.test');
  assert.equal(await run(()=>raw(2,4).startsWith('=')),true);
  await press('Control+z');
  assert.equal((await filled(2))[3],'');
  await press('Control+y');
  assert.deepEqual(await filled(2),first);
  await press('Control+PageDown');
  await go('A1:B5');await menu('Data','Flash Fill…');
  await p.waitForFunction(()=>document.querySelector('.flash-status')?.textContent.includes('Enter one'));
  await example('B2').fill('Lovelace, A.');await ready();
  assert.equal(await example('B3').getAttribute('placeholder'),'Hopper, G.');
  await example('B3').fill('Grace');
  await p.waitForFunction(()=>document.querySelector('.flash-dialog .problem')?.textContent);
  assert.equal(await ok.isDisabled(),true);
  assert.equal((await filled(1))[2],'');
  await example('B3').fill('Hopper, G.');await ready();await ok.click();
  assert.deepEqual(await filled(1),['Name','Lovelace, A.','Hopper, G.','星, 李.','García, J.']);
  await press('Control+PageDown');
  await go('B2:B5');await press('Control+e');
  await example('B2').fill('0004');await ready();await ok.click();
  assert.deepEqual(await filled(1),['Digits','0004','1533','0059','0000']);
  await go('A2:C5');await press('Control+e');
  await field('Source range').fill('B2:B5');await example('C2').fill('=0004+2');await ready();await ok.click();
  assert.deepEqual(await filled(2),['Clean','=0004+2','=1533+2','=0059+2','=0000+2']);
  assert.equal(await run(()=>model.getCellType(book.index,4,3)),2);
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Flash.xlsx',bytes);
  await openFile('Filled.xlsx',bytes);await p.waitForFunction(()=>book.name==='Filled');
  assert.equal(await run(()=>model.getCell(2,4,2).text),'0059');
  assert.equal(await run(()=>model.getCell(2,4,3).text),'=0059+2');
  assert.equal(await run(()=>model.getCellType(2,4,3)),2);
  await run(()=>{
    const t=sheet('Example',[['Mouse 56','56'],['Rain 22'],['Lake 93']]);
    t.protection={sheet:true};t.styles.B2={locked:false};
    loadBook({name:'Locked',index:0,sheets:[t]});
  });
  await go('B2');await press('Control+e');await ready();await ok.click();
  assert.deepEqual(await filled(1),['56','22','']);
});
