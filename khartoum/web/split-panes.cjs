'use strict';
const fs=require('node:fs'),{unzipSync,strFromU8,zipSync,strToU8}=require('fflate');
require('./harness.cjs')('Split panes, independent scrolling, selection, view settings and XLSX',async({p,assert,run,press,go,menu,exportFile,openFile})=>{
  await p.waitForFunction(()=>window.khartoumReady);
  const shot=async name=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-split-'+name+'.png'})};
  const split=()=>menu('View','Split'),remove=()=>menu('View','Remove split');
  const point=()=>p.inputValue('#address');
  const state=()=>run(()=>current().split);
  const pane=name=>p.locator('[data-pane="'+name+'"]');
  const box=(name,x,y)=>pane(name).locator('tr[data-y="'+y+'"] td[data-x="'+x+'"]');
  const offsets=()=>run(()=>Object.fromEntries(splitState.all.map(({port,name})=>[name,[port.scrollLeft,port.scrollTop]])));
  const unique=async()=>assert.deepEqual(await run(()=>{
    const ids=Array.from(document.querySelectorAll('[id]'),el=>el.id);
    return ids.filter((id,i)=>ids.indexOf(id)<i);
  }),[]);
  await run(()=>{
    const b=weekendWorkbook();
    b.sheets.push(sheet('Other',[['30']]));
    loadBook(b);
  });
  await go('G6');await split();
  assert.equal(await p.locator('#paneFrame [data-pane]').count(),4);
  assert.equal((await state()).active,'bottomRight');
  assert.deepEqual((await state()).bottomRight,[6,5]);
  await shot('four');await unique();
  assert.equal(await box('topRight',6,0).textContent(),'Weekend');
  await box('bottomLeft',1,5).click();
  assert.equal(await point(),'B6');assert.equal((await state()).active,'bottomLeft');
  await press('1');await press('3');await press('0');await press('Enter');
  assert.equal(await box('topRight',8,1).textContent(),'2,560');
  assert.equal(await run(()=>valueAt(2,5)),'145');
  await press('Control+z');
  assert.equal(await box('topRight',8,1).textContent(),'2,540');
  await press('Control+y');
  assert.equal(await box('topRight',8,1).textContent(),'2,560');
  await go('G15');await press('=');
  await box('topLeft',1,1).click();
  assert.equal(await p.inputValue('#formula'),'=B2');
  assert(await box('topLeft',1,1).evaluate(td=>td.classList.contains('reference')));
  await press('Enter');
  assert.equal(await run(()=>valueAt(6,14)),'180');
  await box('topLeft',1,1).click();await press('F6');
  assert.equal((await state()).active,'topRight');
  await press('Shift+F6');assert.equal(await point(),'B2');
  await press('F6');await press('F6');await press('F6');assert.equal((await state()).active,'bottomRight');
  await press('F6');assert.equal(await run(()=>!!document.activeElement.closest('footer')),true);
  await press('Shift+F6');assert.equal(await run(()=>document.activeElement===grid),true);
  await run(()=>{view.scrollTo(1250,2450);showWindow()});
  assert.deepEqual(await offsets(),{topLeft:[0,0],topRight:[1250,0],bottomLeft:[0,2450],bottomRight:[1250,2450]});
  await pane('topLeft').evaluate(port=>port.scrollTo(100,125));
  await p.waitForFunction(()=>document.querySelector('[data-pane="bottomLeft"]').scrollLeft===100);
  assert.deepEqual(await offsets(),{topLeft:[100,125],topRight:[1250,125],bottomLeft:[100,2450],bottomRight:[1250,2450]});
  await run(()=>{switchTo(1);switchTo(0)});
  const saved=await state();
  assert(saved.topLeft[0]>0&&saved.topLeft[1]>0);
  assert(saved.bottomRight[0]>6&&saved.bottomRight[1]>40);
  await run(()=>{saveCustomView('Split view',false,false);scale(120)});
  assert.equal((await state()).x,saved.x);
  await remove();assert.equal(await p.locator('.split-viewport').count(),0);
  await run(()=>showCustomView(book.customViews[0].id));
  assert.deepEqual((await state()).bottomRight,saved.bottomRight);
  await run(()=>loadBook(JSON.parse(serializeBook())));
  assert.deepEqual((await state()).topLeft,saved.topLeft);
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Split.xlsx',bytes);
  const files=unzipSync(bytes),part='xl/worksheets/sheet1.xml',xml=strFromU8(files[part]);
  assert.equal(xml.match(/state="split"/g).length,2);assert.equal(xml.match(/<selection /g).length,5);
  await openFile('Panes.xlsx',bytes);await p.waitForFunction(()=>book.name==='Panes');
  assert.deepEqual(await state(),saved);
  await remove();
  await run(()=>showCustomView(book.customViews[0].id));
  assert.equal((await state()).x,saved.x);
  await unique();
  await remove();await go('A9');await split();
  assert.equal((await state()).x,0);assert.equal((await state()).active,'bottomLeft');
  assert.deepEqual((await state()).bottomRight,[0,8]);
  const row=p.getByRole('separator',{name:'Row split'});
  const pos=await row.boundingBox(),start=(await state()).y;
  await p.mouse.move(pos.x+60,pos.y+3);await p.mouse.down();
  await p.mouse.move(pos.x+60,pos.y+53,{steps:5});await p.mouse.up();
  assert.equal((await state()).y,start+750);
  await row.focus();await press('ArrowUp');assert.equal((await state()).y,start+570);
  await press('Delete');assert.equal(await state(),undefined);
  await press('Control+z');assert.equal((await state()).y,start+570);
  await menu('View','Freeze top row');assert.equal(await state(),undefined);
  assert.equal(await run(()=>gridState.y.fixed),1);
  await go('D1');await split();
  assert.equal((await state()).y,0);assert.equal((await state()).active,'topRight');
  assert.deepEqual(await run(()=>[gridState.x.fixed,gridState.y.fixed]),[0,0]);
  await run(()=>{scale(100);view.scrollTo(0,0);showWindow()});
  await pane('topLeft').evaluate(port=>port.scrollTo(520,1420));
  await p.waitForFunction(()=>view.scrollTop===1420);
  assert.deepEqual(await offsets(),{topLeft:[520,1420],topRight:[0,1420]});
  await remove();await go('A1');await split();
  const vertical=p.getByRole('separator',{name:'Column split'});
  assert.equal((await state()).active,'topLeft');
  await vertical.dblclick({position:{x:3,y:55}});
  assert.equal((await state()).x,0);assert((await state()).y>0);
  await row.dblclick();assert.equal(await state(),undefined);
  // These are the three pane forms written by XlsxWriter, with default
  // state="split" omitted. Distances are twips, not row or column counts.
  for(const [attrs,selections,pair,key,at] of [
    ['xSplit="6135" ySplit="3000" topLeftCell="G10" activePane="bottomRight"',[['topRight','G1'],['bottomLeft','A10'],['bottomRight','G16']],[6,9],'bottomRight','G16'],
    ['ySplit="2100" topLeftCell="A121"',[['bottomLeft','A121']],[0,120],'topLeft','A1'],
    ['xSplit="3825" topLeftCell="K1"', [['topRight','K1']],[10,0],'topLeft','A1']
  ]){
    const input='<sheetView workbookViewId="0"><pane '+attrs+'/>'+selections.map(([name,cell])=>
      '<selection pane="'+name+'" activeCell="'+cell+'" sqref="'+cell+'"/>').join('')+'</sheetView>';
    files[part]=strToU8(xml.replace(/<sheetView .*?<\/sheetView>/,input));
    await run(bytes=>loadBook(fromExcel(Uint8Array.from(bytes),'Other')),Array.from(zipSync(files)));
    assert.deepEqual((await state()).bottomRight,pair);
    assert.equal((await state()).active,key);assert.equal(await point(),at);
  }
  await go('XFD1048576');
  assert.equal(await point(),'XFD1048576');assert.equal((await state()).active,'topLeft');
  assert(await run(()=>!!cell(a.x,a.y)&&gridState.byRow.size<100));
  await p.setViewportSize({width:390,height:760});
  await p.waitForFunction(()=>view.clientWidth<235);
  await shot('narrow');await unique();
  await run(()=>{toggleSplit();goTo('C8');toggleSplit()});
  await shot('phone');
  assert(await run(()=>splitState.all.every(({port})=>port.clientWidth>95&&port.clientHeight>62)));
  assert(await run(()=>document.documentElement.scrollWidth<=innerWidth));
  const invalid=await run(()=>{
    const next=JSON.parse(serializeBook());
    next.sheets[0].split.cells.topLeft=[0,1048576];
    try{loadBook(next);return 'accepted'}catch(e){return e.message}
  });
  assert.match(invalid,/Invalid split/);
});
