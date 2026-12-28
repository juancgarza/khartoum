'use strict';
const fs=require('node:fs');
require('./harness.cjs')('Name Manager, sheet scope, qualified lambdas, creation, comments and formula-safe renaming',
async({p,assert,run,go,press,menu,exportFile,openFile})=>{
  const load=()=>run(()=>{
    const s=sheet('Main',[
      ['4','=Cost+1',"='Q1''s total'!Cost+Cost","='Q1''s total'!Charge(A1)",'=LET(Cost,20,Cost)+Cost','=Twice(Cost)'],
      ['3','=Calc','=IF(Cost>0,"Cost",0)','=LET(y,Cost,Cost,3,y+Cost)','=LAMBDA(Cost,Cost+1)(Cost)'],
      ['Budget','Net price','Gross','Gross','2026','A1','2nd place','Jalapeño'],
      ['North','11','12','13','14','15','16','17'],
      ['South','12','13','14','15','16','17','18'],
      ['East','13','14','15','16','17','18','19']
    ]);
    s.styles.B3={bold:true};
    s.validations=[{range:[12,1,12,4],kind:'custom',predicate:'M2<=Cost'}];
    s.rules=[{range:[1,3,1,5],rule:{type:'Formula',formula:'B4>Cost',format:{font:{b:true}}}}];
    const q=sheet("Q1's total",[['7','=Cost','=Charge(3)'],['4','=SUM(Amounts)']]);
    loadBook({name:'Defined',index:0,sheets:[s,q],names:[
      {name:'Cost',formula:'Main!$A$1',comment:'Amount per item'},
      {name:'Cost',scope:1,formula:"'Q1''s total'!$A$1"},
      {name:'Amounts',scope:1,formula:'$A$1:$A$2'},
      {name:'Charge',scope:1,formula:'LAMBDA(q,q*Cost)'},
      {name:'Calc',formula:'Cost+1'},
      {name:'Twice',formula:'LAMBDA(Cost,Cost*2)'},
      {name:'BadRef',formula:'#REF!'},
      {name:'_private',hidden:true,formula:'2'}
    ]});
  });
  await load();
  const dlg=p.locator('.name-panel'),item=label=>dlg.locator('.name-item').filter({hasText:new RegExp('^'+label)});
  const page=p.locator('dialog.panel[open]').last();
  const btn=(label,dialog=page)=>dialog.getByRole('button',{name:label,exact:true});
  const field=label=>page.getByLabel(label,{exact:true});
  const check=async()=>assert.deepEqual(await run(()=>[seq(5).map(x=>valueAt(x+1,0)),seq(4).map(x=>valueAt(x+1,1)),
    model.getCell(1,1,2).text,model.getCell(1,1,3).text,model.getCell(1,2,2).text]),
    [['5','11','28','24','8'],['5','Cost','7','5'],'7','21','11']);
  await check();
  await go("'Q1''s total'!Cost");
  assert.deepEqual(await run(()=>[book.index,a.x,a.y]),[1,0,0]);
  await go('B2');await go('Cost');
  assert.deepEqual(await run(()=>[book.index,a.x,a.y,sourceArea('Cost').i]),[1,0,0,1]);
  await go('Main!B1');await press('Control+F3');
  assert.equal(await dlg.locator('.name-item').count(),7);
  await field('Filter names').selectOption('error');
  assert.equal(await dlg.locator('.name-item').count(),1);
  assert.equal(await item('BadRef').count(),1);
  await field('Filter names').selectOption('book');
  await field('Search names').fill('Amount per item');
  assert.equal(await dlg.locator('.name-item').count(),1);
  await item('Cost').click();
  await field('Search names').fill('');await field('Filter names').selectOption('all');
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-names.png'});
  await p.setViewportSize({width:390,height:844});
  assert.ok(await dlg.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-names-mobile.png'});
  await p.setViewportSize({width:1320,height:884});
  await field('Filter names').selectOption('book');await item('Cost').click();await btn('Edit').click();
  await field('Name').fill('UnitRate');await field('Comment').fill('Budget rate');await btn('Save').click();
  await check();
  assert.deepEqual(await run(()=>[raw(1,0),raw(2,0),raw(4,0),raw(3,1),raw(4,1),
    current().rules[0].rule.formula,current().validations[0].predicate,book.names.find(n=>n.name==='Twice').formula,
    book.sheets[1].rows[0][1]]),['=UnitRate+1',"='Q1''s total'!Cost+UnitRate",'=LET(Cost,20,Cost)+UnitRate',
    '=LET(y,UnitRate,Cost,3,y+Cost)','=LAMBDA(Cost,Cost+1)(UnitRate)','B4>UnitRate','M2<=UnitRate','LAMBDA(Cost,Cost*2)','=Cost']);
  await press('Control+F3');await field('Filter names').selectOption('sheet');await item('Cost').click();
  await btn('Edit').click();await field('Name').fill('LocalRate');await btn('Save').click();
  assert.deepEqual(await run(()=>[raw(2,0),book.sheets[1].rows[0][1],book.names.find(n=>n.name==='Charge').formula]),
    ["='Q1''s total'!LocalRate+UnitRate",'=LocalRate','LAMBDA(q,q*LocalRate)']);
  await check();
  await run(()=>writeCells(()=>set(0,0,'6')));
  assert.equal(await run(()=>valueAt(3,0)),'42');
  await press('Control+z');await check();
  await go('A3:H6');await press('Control+Shift+F3');
  await field('Top row').check();await field('Left column').check();
  assert.equal(await p.locator('.name-line').count(),10);
  await btn('Create').click();
  assert.deepEqual(await run(()=>book.names.slice(-10).map(n=>n.name)),
    ['Net_price','Gross','Gross_2','_2026','_A1','_2nd_place','Jalapeño','North','South','East']);
  assert.deepEqual(await run(()=>[sourceArea('South').range,sourceArea('Jalapeño').range]),[[1,4,7,4],[7,3,7,5]]);
  await go('J2');await p.keyboard.type('=SUM(');await press('F3');
  const choice=await field('Paste name').locator('option').filter({hasText:'Net_price'}).getAttribute('value');
  await field('Paste name').selectOption(choice);await btn('Insert').click();
  await p.waitForFunction(()=>document.activeElement.id==='editor');
  assert.equal(await p.inputValue('#editor'),'=SUM(Net_price');
  assert.deepEqual(await run(()=>[edit.selectionStart,edit.selectionEnd,bar.value]),[14,14,'=SUM(Net_price']);
  await p.keyboard.type(')');await press('Enter');
  assert.equal(await run(()=>raw(9,1)),'=SUM(Net_price)');
  assert.equal(await run(()=>valueAt(9,1)),'36');
  await go('K1');await run(()=>writeCells(()=>set(10,0,'=SUM(Jalapeño)')));
  assert.equal(await run(()=>valueAt(10,0)),'54');
  await press('Control+F3');await field('Search names').fill('Net_price');await item('Net_price').click();await btn('Delete').click();
  assert.match(await page.textContent(),/J2/);
  await btn('Delete').click();await p.waitForFunction(()=>document.querySelectorAll('dialog[open]').length===0);
  assert.equal(await run(()=>valueAt(9,1)),'#NAME?');
  await press('Control+z');assert.equal(await run(()=>valueAt(9,1)),'36');
  await go('A9');await press('F3');await btn('Paste list').click();
  assert.deepEqual(await run(()=>{const row=current().rows.findIndex((r,i)=>i>=8&&r?.[0]==='BadRef');return [raw(1,row),valueAt(1,row)]}),["'=#REF!",'=#REF!']);
  await press('Control+z');
  await go('B4:B6,D4:D6');await press('Control+F3');await btn('New name…').click();
  assert.equal(await field('Formula').inputValue(),"='Main'!$B$4:$B$6,'Main'!$D$4:$D$6");
  await field('Name').fill('Lanes');await btn('Save').click();
  await go('N1');
  await run(()=>writeCells(()=>{
    ['=SUM(Lanes)','=INDEX(Lanes,2,1,2)','=SUM(Lanes 4:4)','=AREAS(Lanes)','=SUM(B4:B6 C4:C6)',
      '=SUM((B4:B6,D4:D6))','=SUM(Lanes 5:6)','=IF(FALSE,SUM(Lanes),8)'].forEach((v,i)=>set(13,i,v));
  }));
  const areas=async()=>assert.deepEqual(await run(()=>seq(8).map(y=>valueAt(13,y))),
    ['78','14','24','2','#NULL!','78','54','8']);
  await areas();
  assert.deepEqual(await run(()=>directReferences(raw(13,7),0,13,7).map(v=>v.range)),[[1,3,1,5],[3,3,3,5]]);
  await run(()=>writeCells(()=>set(3,4,'17')));
  assert.equal(await run(()=>valueAt(13,0)),'81');
  await press('Control+z');await areas();
  await press('Control+F3');await field('Search names').fill('Lanes');
  assert.match(await dlg.textContent(),/2 areas/);
  await btn('Go To').click();
  await p.waitForFunction(()=>activeAreas()?.ids.length===6);
  assert.equal(await run(()=>areaListText()),'B4:B6, D4:D6');
  await go('A1');await go('Lanes');assert.equal(await run(()=>activeAreas()?.ids.length),6);
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Names.xlsx',bytes);
  await openFile('Names again.xlsx',bytes);
  await p.waitForFunction(()=>book.name==='Names again');
  await check();
  assert.equal(await run(()=>lookupDefinition('UnitRate').comment),'Budget rate');
  await areas();
  assert.equal(await run(()=>valueAt(10,0)),'54');
  await run(()=>{change(()=>{model.renameSheet(1,'North');book.sheets[1].name='North';refreshFormulas()})});
  assert.deepEqual(await run(()=>[raw(2,0),valueAt(2,0),raw(3,0),valueAt(3,0)]),['=North!LocalRate+UnitRate','11','=North!Charge(A1)','28']);
});
