'use strict';
const fs=require('node:fs');
require('./harness.cjs')('Moving a spill on a copy, reference updates, user checks, revision guards, rollback, Undo and Excel exchange',
async({p,run,assert,press,go,menu,openFile,exportFile})=>{
  const requests=[];
  p.on('request',r=>{if(/^https?:/i.test(r.url()))requests.push(r.url())});
  const win=p.locator('.spill-window'),button=name=>win.getByRole('button',{name,exact:true});
  const click=name=>button(name).click({timeout:5000});
  const status=win.getByRole('status'),input=label=>win.getByLabel(label,{exact:true});
  const close=()=>click('Close Inspect spill');
  const inspect=async()=>{await menu('Audit','Inspect spill…');await click('Move formula…')};
  const snap=async tag=>{
    assert(await win.evaluate(el=>el.scrollWidth<=el.clientWidth+1&&el.querySelector('.tool-body').scrollWidth<=el.clientWidth+1),tag);
    if(process.env.SHOTS&&process.env.AUDIT_OUT)await p.screenshot({path:process.env.AUDIT_OUT+'/spill-review-'+tag+'.png'});
  };
  const load=async()=>{
    await run(()=>{
      const s=sheet('Ticket desk',[['=SEQUENCE(4,4)','','','','=SUM($A$1#)'],['','Booked'],['','','','=""']]);
      s.merges=[[1,3,2,3]];s.styles.A1={bold:true};s.styles.F1={italic:true};
      const other=sheet('Review',[["=INDEX('Ticket desk'!A1#,4,4)","='Ticket desk'!$A1*2",'="A1"']]);
      loadBook({name:'Ticketing',index:0,sheets:[s,other]});
    });
    await go('A1');
  };
  const target=input('Target cell'),commit=button('Move formula');
  const preview=async(allowed,pattern)=>{
    await click('Preview move');
    await p.waitForFunction(()=>!document.querySelector('.spill-window button[aria-label="Preview move"]').disabled);
    assert.match(await status.innerText(),pattern);
    assert.equal(await commit.isEnabled(),allowed,await win.innerText());
  };
  await load();const text=()=>run(()=>serializeBook()),before=await text();
  await inspect();
  assert.equal(await target.inputValue(),'F1');assert(await commit.isDisabled());
  for(const [value,message] of [['E1',/empty/],['B2',/empty/],['XFD1',/edge/],['#REF!',/single/],['Review!G2',/single/]]){
    await target.fill(value);await preview(false,message);assert.equal(await text(),before);
  }
  await click('Find space');
  await win.getByText('Check a result before moving').click();
  await input('Check cell').fill('E1');await preview(false,/both check/);
  await input('Expected number').fill('130');await preview(false,/would be 136.*Expected 130/);
  assert.equal(await text(),before);assert(await win.getByRole('table',{name:'Proposed spill'}).isVisible());
  await input('Expected number').fill('136');await preview(true,/136 verified/);
  assert.match(await win.innerText(),/3 dependent formulas updated/);
  const outline=p.locator('#grid .spill-edge.is-proposed');
  assert(await outline.count()>=6);
  await win.locator('.spill-effects summary').first().click();
  assert.match(await win.innerText(),/SUM\(\$F\$1#\)/);
  await snap('desktop');await p.setViewportSize({width:360,height:754});await snap('phone');
  await p.setViewportSize({width:1320,height:884});
  assert.equal(await text(),before);
  await target.fill('G2');assert(await commit.isDisabled());assert.equal(await outline.count(),0);
  await click('Back');await close();assert.equal(await text(),before);
  await inspect();await preview(true,/Preview only/);await click('Move formula');
  await win.waitFor({state:'hidden',timeout:5000});
  assert.equal(await p.inputValue('#address'),'F1');
  const result=()=>run(()=>{
    const [s,other]=book.sheets;
    return [s.rows[0][0]??'',s.rows[0][5],s.rows[0][4],valueAt(4,0),valueAt(5,0),valueAt(8,3),
      s.rows[1][1],s.rows[2][3],s.merges,other.rows[0],model.getCell(1,1,1).text,model.getCell(1,1,2).text];
  });
  const after=['','=SEQUENCE(4,4)','=SUM($F$1#)','136','1','16','Booked','=""',[[1,3,2,3]],
    ["=INDEX('Ticket desk'!F1#,4,4)","='Ticket desk'!$F1*2",'="A1"'],'16','2'];
  assert.deepEqual(await result(),after);
  assert.deepEqual(await run(()=>[current().styles.A1,current().styles.F1]),[{bold:true},{italic:true}]);
  await press('Control+z');assert.equal(await text(),before);assert.equal(await p.inputValue('#address'),'A1');
  await press('Control+y');assert.deepEqual(await result(),after);
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Moved.xlsx',bytes);
  await openFile('Moved.xlsx',bytes);await p.waitForFunction(()=>book.name==='Moved');
  assert.deepEqual(await result(),after);
  await load();await inspect();await preview(true,/Preview only/);
  await run(()=>change(()=>put(current(),5,2,'reservation')));
  assert.equal(await commit.count(),0);assert.equal(await outline.count(),0);
  assert.equal(await run(()=>valueAt(5,2)),'reservation');
  await close();
  // A new error can still result from a move to perfectly empty cells.
  await run(()=>loadBook({name:'Conflict',index:0,sheets:[sheet('Test',[['=SEQUENCE(2,2)','','=IF(D1=1,1/0,9)'],['1']])]}));
  await go('A1');await inspect();assert.equal(await target.inputValue(),'D1');
  const prior=await text();await preview(false,/different error/);await close();
  assert.equal(await text(),prior);
  await run(()=>change(()=>put(current(),2,0,'=SUM(A1:A8)')));
  await inspect();await preview(false,/larger range/);await close();
  await run(()=>change(()=>put(current(),2,0,'=INDIRECT("A1")')));
  await inspect();await preview(false,/indirect/);await close();
  await load();
  await run(()=>change(()=>book.sheets[1].hidden=true));
  await inspect();await preview(false,/hidden cells/);await close();
  // Test the full commit path with a corrupted worker observation.
  await load();
  const clean=await text();
  const failed=await run(async()=>{
    const {signal}=new AbortController(),guard=()=>{};
    const review=await previewSpillMove("'Ticket desk'!A1",'F1',signal,guard,()=>{});
    review.test.results[0].cells.delete(5);
    try{await applySpillMove(review,signal,guard)}catch(error){return error.message}
  });
  assert.match(failed,/changed/);assert.equal(await text(),clean);
  // The source check will also catch a changed input in the synchronous
  // portion of the transaction, where an exception must restore the book.
  const rollback=await run(async()=>{
    const {signal}=new AbortController(),guard=()=>{};
    const review=await previewSpillMove("'Ticket desk'!A1",'F1',signal,guard,()=>{});
    const original=writeSpillMove;
    try{
      writeSpillMove=(target,plan)=>{
        original(target,plan);
        if(target===book)put(target.sheets[0],8,6,'unexpected');
      };
      await applySpillMove(review,signal,guard);
    }catch(error){return error.message}finally{writeSpillMove=original}
  });
  assert.match(rollback,/changed/);assert.equal(await text(),clean);
  await inspect();await click('Preview move');await click('Back');
  assert.equal(await commit.count(),0);await close();assert.equal(await text(),clean);
  assert.deepEqual(requests,[]);
},{offline:true});
