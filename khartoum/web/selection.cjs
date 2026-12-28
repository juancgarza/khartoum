'use strict';
require('./harness.cjs')('Go To, special cells, disjoint selections, visibility and undo',
async({p,assert,go,press,run,menu})=>{
  const load=()=>run(()=>{
    const s=sheet('Audit',[
      ['Item','Budget','Actual','Variance','Flag','Test'],
      ['Hay','20','20','=C2-B2','TRUE','=B2+10'],
      ['Grain','9','8','=C3-B3','FALSE','=1/0'],
      ['Shoes','16','','=C4-B4','TRUE','=""'],
      ['Fees','21','21','=C5-B5','','=NA()'],
      ['Total','=SUM(B2:B5)','=SUM(C2:C5)','=C6-B6','','=B6*2']
    ]);
    put(s,7,1,'=SEQUENCE(3,2)');
    s.notes={B2:'Ask',B5:'Checked'};s.styles.C2={locked:false};s.styles.C4={locked:false};
    s.validations=[{range:[4,1,4,4],kind:'list',options:['TRUE','FALSE']},
      {range:[6,5,6,6],kind:'list',options:['North']},{range:[10,1,10,1],kind:'list',options:['TRUE','FALSE']}];
    loadBook({name:'Audit',index:0,sheets:[s,sheet("Pace, D'oro",[['1','2'],['3','4']])],
      names:[{name:'Spend',formula:'=Audit!$B$2:$B$5'}]});
  });
  const chosen=()=>run(()=>[...collectAreas()].map(id=>ref(...selectionPoint(id))).sort());
  const cursor=()=>run(()=>ref(a.x,a.y));
  const check=async expected=>assert.deepEqual(await chosen(),expected.slice().sort());
  const errors=p.locator('.special-dialog');
  await load();
  await go('A2:F6');await press('Control+g');
  const goto=p.locator('.go-dialog');
  await goto.getByLabel('Named ranges and tables').selectOption('Spend');
  await goto.locator('.primary').click();
  assert.equal(await p.inputValue('#address'),'B2:B5');
  await go('A2:F6');await press('F5');await goto.getByText('Special…').click();
  await errors.getByLabel('Formulas',{exact:true}).check();
  for(const name of ['Numbers','Text','Logicals'])await errors.getByLabel(name).uncheck();
  await p.waitForFunction(()=>document.querySelector('.special-count')?.textContent==='2 matches');
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-special.png'});
  await p.setViewportSize({width:390,height:844});
  assert.ok(await errors.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-special-phone.png'});
  await p.setViewportSize({width:1320,height:884});
  await errors.locator('button.primary').click();
  await check(['F3','F5']);
  assert.equal(await p.locator('td[aria-selected=true]').count(),2);
  await press('Control+b');
  assert.deepEqual(await run(()=>[2,3,4].map(y=>!!styleAt(5,y).bold)),[true,false,true]);
  await check(['F3','F5']);
  await press('Tab');assert.equal(await cursor(),'F5');
  await press('Shift+Enter');assert.equal(await cursor(),'F3');
  await press('Delete');
  assert.deepEqual(await run(()=>[raw(5,2),raw(5,3),raw(5,4)]),['','=""','']);
  await press('Control+z');await check(['F3','F5']);
  await go('B2:F5');await menu('Edit','Go To Special…');
  await errors.getByLabel('Blanks',{exact:true}).check();
  await errors.locator('button.primary').click();
  await check(['C4','E5']);
  await press('Escape');await go('B2:D5');
  await run(()=>selectSpecial('blanks'));
  assert.equal(await cursor(),'C4');
  await go('G2:G5,I6:I7');await p.keyboard.type('=B2*2');await press('Control+Enter');
  assert.deepEqual(await run(()=>[raw(6,1),raw(6,4),raw(8,5),raw(8,6),raw(7,4)]),['=B2*2','=B5*2','=D6*2','=D7*2','']);
  await press('Control+z');await check(['G2','G3','G4','G5','I6','I7']);
  await press('Control+y');assert.equal(await run(()=>raw(8,5)),'=D6*2');
  await press('Control+z');await press('Escape');
  await p.click('#cell-A2');await p.click('#cell-C3',{modifiers:['Control']});
  await check(['A2','C3']);
  await p.click('#cell-C3',{modifiers:['Control']});await check(['A2']);
  await p.keyboard.down('Control');await p.locator('#cell-C3').dragTo(p.locator('#cell-D4'));await p.keyboard.up('Control');
  await check(['A2','C3','D3','C4','D4']);
  await go('B2:C5');await run(()=>selectSpecial('row'));
  await check(['C3','C4']);
  await go('D2:D6');
  await assert.rejects(run(()=>selectSpecial('column')),/No cells matched/);
  await go('A1');await run(()=>selectSpecial('notes'));await check(['B2','B5']);
  await go('E2');await run(()=>selectSpecial('validation',{same:true}));
  await check(['E2','E3','E4','E5','K2']);
  await go('C2');await run(()=>selectSpecial('unlocked'));await check(['C2','C4']);
  await go('I3');await run(()=>selectSpecial('array'));assert.equal(await p.inputValue('#address'),'H2:I4');
  await go('B3');await press('Control+Shift+8');assert.equal(await p.inputValue('#address'),'A1:F6');
  await go('D3');await press('Control+[');await check(['B3','C3']);
  await go('B2');await press('Control+]');await check(['B6','D2','F2']);
  await go('F6');await run(()=>selectSpecial('precedents',{indirect:true}));
  await check(['B6','B2','B3','B4','B5']);
  await go("'Pace, D''oro'!A1,B2");assert.equal(await run(()=>book.index),1);await check(['A1','B2']);
  await load();await go('A2,A4,C2,C4');
  assert.equal(await run(()=>captureRange().text),'Hay\t20\nShoes\t');
  await go('A2');await press('Control+c');await go('G5,I7');await press('Control+v');
  assert.deepEqual(await run(()=>[raw(6,4),raw(7,5),raw(8,6)]),['Hay','','Hay']);
  await press('Control+z');
  await run(()=>change(()=>{current().hiddenCols=[1];current().hiddenRows=[2]},true));
  await go('A2:C4');await press('Alt+;');
  await check(['A2','C2','A4','C4']);
  assert.equal(await run(()=>captureRange().text),'Hay\t20\nShoes\t');
  await run(()=>{goTo('C2,C5');current().protection={sheet:true}});
  await press('Delete');assert.equal(await run(()=>raw(2,1)),'20');
  await run(()=>{current().protection=null;goTo('A1,XFD1048576')});
  await check(['A1','XFD1048576']);
  assert.equal(await run(()=>activeAreas().text),'A1,XFD1048576');
});
