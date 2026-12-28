'use strict';
require('./harness.cjs')('Explain actual calculations beside the sheet, pin inputs and withhold hidden evidence',
async({p,run,assert,go,menu,press})=>{
  const requests=[];p.on('request',r=>{if(/^https?:/i.test(r.url()))requests.push(r.url())});
  const pane=p.locator('#formulaExplanation');
  const formula=pane.locator('.ex-formula');
  const info=()=>pane.innerText();
  const visit=async text=>{await go(text);await pane.locator('.ex-result strong').filter({hasText:text}).waitFor({timeout:4000})};
  const click=name=>pane.getByRole('button',{name,exact:true}).click();
  const show=async()=>{await menu('Audit','Explain formula…');await pane.waitFor()};
  const shot=async tag=>{
    if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:process.env.AUDIT_OUT+'/explain-'+tag+'.png'});
  };
  await run(()=>loadBook(matineeWorkbook()));await go('Orders!E3');
  const initial=await run(()=>[serializeBook(),undo.length]);
  await show();assert.equal(await formula.innerText(),'=[@Seats]*[@Price]');
  assert.match(await info(),/Orders!C3.*Seats.*2.*Orders!D3.*Price.*\$24.*Multiply/s);
  await shot('order');
  await click('Orders!C3');
  assert.equal(await p.inputValue('#address'),'C3');
  assert.equal(await pane.getByRole('checkbox').isChecked(),false);
  assert.equal(await formula.innerText(),'=[@Seats]*[@Price]');
  assert.deepEqual(await run(()=>[serializeBook(),undo.length]),initial);
  await p.keyboard.type('5');await press('Enter');
  await pane.locator('.ex-result').filter({hasText:'$120'}).waitFor({timeout:4500});
  await click('Go to formula');assert.equal(await p.inputValue('#address'),'E3');
  await pane.getByRole('checkbox').check();
  await visit('Matinee!E5');
  assert.equal(await formula.innerText(),'=SUM(OpeningWeek[Gross])');
  await click('Daily!E2:E8');
  assert.deepEqual(await run(()=>[current().name,...rect()]),['Daily',4,1,4,7]);
  assert.equal(await formula.innerText(),'=SUM(OpeningWeek[Gross])');
  await click('Evaluate step by step');await p.locator('.evaluate-panel[open]').waitFor();
  await press('Escape');await pane.getByRole('button',{name:'Close formula explanation'}).focus();await press('Escape');
  await pane.waitFor({state:'detached'});
  await run(()=>loadBook({name:'Decisions',index:0,sheets:[sheet('Order',[
    ['=IF(B1>=3,Rates!A1*2+1,1/0)','=4+1','=LET(tax,IFERROR(9/0,4),SEQUENCE(2,1,tax*3))','=C1+C2','=12/0'],
    ['=IFERROR(VLOOKUP(1,B5:C10,2,FALSE),4)','=IF({TRUE,FALSE},12,0)'],
    ['="🐴" & "B"','=SUM(B5:C10)'],
    ['=ROUND((2 - 0.75) * 50%, 2)'],['','2','45'],
    ['=IF(FALSE,1/0)'],['=IFERROR(IFNA(NA(),3),0)']
  ]),sheet('Rates',[['=7*2']])]}));
  await go('A1');await show();
  assert.match(await info(),/is at least 3.*test is true.*Multiply Rates!A1 by 2.*29/s);
  assert.doesNotMatch(await info(),/#DIV\/0!/);await shot('branch');
  await visit('Order!C1');
  assert.match(await info(),/#DIV\/0!.*fallback.*Multiply tax by 3.*2 × 1 sequence/s);
  assert.match(await info(),/local names tax/);
  await visit('Order!A2');assert.match(await info(),/first column.*fallback/s);
  await visit('Order!A3');assert.match(await info(),/Join the text of "🐴" and "B"/);
  await visit('Order!B2');assert.match(await info(),/both true and false.*#SPILL!/s);
  await visit('Order!A4');assert.match(await info(),/Subtract 0.75 from 2.*Divide 50 by 100.*2 decimal places/s);
  await visit('Order!A6');assert.match(await info(),/omitted alternative returns FALSE/);
  await visit('Order!A7');assert.match(await info(),/was #N\/A.*No fallback was used/s);
  await visit('Order!B5');assert.match(await info(),/Select a cell containing a formula/);
  await visit('Order!A1');
  await run(()=>change(()=>book.sheets[1].hidden=true));
  await pane.getByText(/Intermediate values are unavailable/).waitFor({timeout:4000});
  assert.equal(await pane.locator('.ex-steps,.ex-inputs').count(),0);
  await run(()=>loadBook(continuityWorkbook()));await pane.waitFor({state:'detached'});
  await go('G18');await show();
  assert.match(await info(),/Add 1 and \$J\$9.*Multiply F18 by \(1\+\$J\$9\).*288/s);await shot('fee');
  await p.setViewportSize({width:390,height:844});
  await p.waitForFunction(()=>{
    const r=cell(a.x,a.y)?.getBoundingClientRect(),v=view.getBoundingClientRect();
    return r&&r.left>=v.left&&r.right<=v.right+1&&r.top>=v.top&&r.bottom<=v.bottom+1;
  },null,{timeout:3000});
  assert(await pane.locator('.ex-result').evaluate(el=>el.scrollHeight<=el.clientHeight+1));
  await shot('phone');
  assert(await pane.evaluate(el=>el.scrollWidth<=el.clientWidth+1&&el.getBoundingClientRect().right<=innerWidth));
  await click('Close formula explanation');assert.deepEqual(requests,[]);
},{offline:true});
