'use strict';
require('./harness.cjs')('Multilevel trace arrows across sheets, dynamic references, spills and errors',async({p,run,go,menu,assert})=>{
  await run(()=>{
    const s=sheet('Profit',[
      ['Item','Units','Price','Total'],['Gates','20','12','=B2*C2'],['Boxes','6','40','=B3*C3'],['Tours','13','7','=B4*C4'],
      ['Gross','','','=SUM(D2:D4)'],['Costs','','','=Rates!A1+B6'],['Profit','','','=D5-D6'],
      ['Target','B2','=INDIRECT(B8)','=C8+B3'],['Bad input','=50/0','=B9*4','=SUM(B9:C9)'],
      ['Spill','=SEQUENCE(2,1,5)','','=B11+1'],['Possible','','','=IF(TRUE,B4,B3)']
    ]);
    s.freezeRows=1;s.widths={0:143,1:114,2:114,3:155};
    loadBook({name:'Profit',index:0,sheets:[s,sheet('Rates',[['120']])]});
  });
  const panel=p.locator('.trace-tool'),lines=p.locator('#trace-arrows .trace-line');
  const label=()=>panel.locator('.trace-list button span').allTextContents();
  const act=(name)=>panel.getByRole('button',{name,exact:true}).click();
  const open=async(addr,d='precedents')=>{await go(addr);await menu('Audit');await p.locator('#menu').getByRole('button',{name:'Trace '+d,exact:true}).click();await panel.waitFor()};
  await open('D7');
  assert.deepEqual(await label(),['D5 → D7','D6 → D7']);
  assert.equal(await lines.count(),2);
  await act('Next level');assert.ok((await label()).includes('D2:D4 → D5'));
  assert.equal(await p.locator('.trace-other-sheet').count(),1);
  await act('Next level');
  assert.ok((await label()).includes('C4 → D4'));
  assert.equal(await p.locator('.trace-range').count(),1);
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-trace.png'});
  await act('Remove last level');
  await act("Go to 'Rates'!A1");
  assert.equal(await run(()=>book.index),1);
  assert.equal(await p.locator('.trace-other-sheet').count(),1);
  await act('Remove arrows');
  await open('Profit!C8');
  assert.deepEqual((await label()).sort(),['B2 → C8','B8 → C8']);
  await open('B2','dependents');
  assert.deepEqual((await label()).sort(),['B2 → C8','B2 → D2']);
  await act('Next level');assert.ok((await label()).includes('C8 → D8'));
  await open('D9','error');
  assert.deepEqual((await label()).sort(),['B9 → C9','B9 → D9','C9 → D9']);
  assert.equal(await panel.locator('button.fault').count(),3);
  await open('D10');await act('Next level');
  assert.ok((await label()).includes('B10 → B11'));
  await open('D11');
  assert.deepEqual((await label()).sort(),['B3 → D11','B4 → D11']);
  await run(()=>writeCells(()=>set(1,1,'24')));
  assert.equal(await panel.count(),0);assert.equal(await lines.count(),0);
  await open('D7');
  await run(()=>{zoom=125;layout();view.scrollTo(0,87);showWindow()});
  const pts=await run(()=>{
    const td=cell(3,6).getBoundingClientRect(),arrow=document.querySelector('#trace-arrows line').getBoundingClientRect();
    return [arrow.left>=td.left,arrow.right<=td.right,arrow.bottom<=td.bottom,arrow.bottom>=td.top];
  });
  assert.deepEqual(pts,[true,true,true,true]);
  await run(()=>{current().styles.D7={hideFormula:true};current().protection={sheet:true};compute();render()});
  await go('D7');await menu('Audit','Trace precedents');assert.equal(await panel.count(),0);
});
