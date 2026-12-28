'use strict';
require('./harness.cjs')('Format Painter snapshots across selected ranges, sheets, conditional rules and undo',
async({p,go,press,run,menu,assert})=>{
  await run(()=>{
    const s=sheet('Styles',[['Item','Total'],['A','7'],['B','=B2+2'],['C','3'],['D','2']]);
    s.styles.A1={bold:true,bg:'#ca1040',color:'#ffffff'};
    s.styles.B1={italic:true,format:'currency'};
    s.styles.B3={choices:['9','10']};
    s.notes={B3:'A note'};
    loadBook({name:'Style book',sheets:[s,sheet('Second',[['Eight','9']])],index:0});
  });
  await go('B4');await run(()=>captureRange(false));
  await go('A1:B1');await p.click('#formatPainter');
  assert.equal(await p.getAttribute('#formatPainter','aria-pressed'),'true');
  await p.click('#cell-A3');
  assert.equal(await p.getAttribute('#formatPainter','aria-pressed'),'false');
  assert.deepEqual(await run(()=>[styleAt(0,2).bg,styleAt(1,2).italic,styleAt(1,2).choices,raw(1,2),current().notes.B3]),
    ['#ca1040',true,['9','10'],'=B2+2','A note']);
  await press('Control+z');
  assert.equal(await run(()=>!!styleAt(0,2).bg),false);
  await go('D1');await run(()=>pasteCells('values'));
  assert.equal(await run(()=>valueAt(3,0)),'3');
  await go('A1');await p.dblclick('#formatPainter');
  assert.equal(await run(()=>formatBrush?.repeat),true);
  const start=await p.locator('#cell-A2').boundingBox(),end=await p.locator('#cell-B4').boundingBox();
  await p.mouse.move(start.x+10,start.y+10);await p.mouse.down();
  await p.mouse.move(end.x+10,end.y+10,{steps:10});await p.mouse.up();
  assert.deepEqual(await run(()=>[styleAt(0,1).bg,styleAt(1,3).bold,raw(1,2),!!styleAt(1,4).bg]),['#ca1040',true,'=B2+2',false]);
  await run(()=>switchTo(1));await p.click('#cell-B1');await press('Escape');
  assert.deepEqual(await run(()=>[styleAt(1,0).bold,valueAt(1,0),!!formatBrush]),[true,'9',false]);
  await run(()=>switchTo(0));await go('B2');await menu('Format','Conditional formatting…');
  await p.fill('.panel input[placeholder=Value]','4');await p.click('.panel .primary');
  await menu('Format','Format Painter');
  await go('C2:C4');await press('Enter');
  assert.deepEqual(await run(()=>[current().rules.map(c=>c.range),!!formatBrush]),[[[1,1,1,1],[2,1,2,3]],false]);
  await run(()=>{current().hiddenRows=[2];updateFilter(1,{op:'gte',text:'3'})});
  await go('A1');await p.click('#formatPainter');await go('E2:E5');await press('Enter');
  assert.deepEqual(await run(()=>[1,2,3,4].map(y=>!!styleAt(4,y).bold)),[true,false,true,false]);
});
