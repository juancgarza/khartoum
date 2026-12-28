'use strict';
const fs=require('node:fs'),path=require('node:path'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Scatter and bubble series, linked labels, independent trends and doughnut rings',
async({p,run,go,menu,press,assert,exportFile,openFile})=>{
  await run(()=>{
    const s=sheet('Race data',[
      ['Laps','Pony','Size','Laps','Mare','Size'],
      ['1','5','2','7','15','4'],['2','8','3','8','17','7'],
      ['3','11','4','9','19','19'],['4','14','5','','','']
    ]);
    loadBook({name:'Races',index:0,sheets:[s,sheet('Dashboard')]});
  });
  const dlg=p.locator('.chart-dialog'),get=label=>dlg.getByLabel(label,{exact:true});
  const open=async(addr,kind)=>{
    await go(addr);await menu('Insert','Chart…');await get('Chart type').selectOption(kind);
  };
  const ok=async()=>{
    assert.equal(await dlg.locator('.problem').textContent(),'');
    await dlg.locator('button.primary').click();assert.equal(await dlg.count(),0);
  };
  await open('A1:B5','scatter');
  await get('Separate ranges per series').check();
  assert.equal(await get('Series 1 name').inputValue(),'=B1');
  await get('Connect points').selectOption('smooth');
  await dlg.getByText('Add series').click();
  await get('Series 2 name').fill('Guest');
  await get('Series 2 X values').fill('D2:D4');
  await get('Series 2 Y values').fill('E2:E5');
  assert.match(await dlg.locator('.problem').textContent(),/equally long/);
  await get('Series 2 Y values').fill('E2:E4');
  assert.equal(await dlg.locator('.smooth-scatter').count(),2);
  await p.setViewportSize({width:390,height:844});
  await get('Series 1 name').scrollIntoViewIfNeeded();
  assert.ok(await dlg.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-pairs-mobile.png'});
  await p.setViewportSize({width:1320,height:884});
  await dlg.getByText('Trendlines and error bars').click();
  await get('Analysis series').selectOption('1');
  await get('Trendline').selectOption('linear');await get('Show equation').check();
  assert.match(await dlg.locator('.fit-caption').textContent(),/2x \+ 1/);
  await get('Chart title').fill('Laps and pace');
  await ok();
  await open('A1:C5','bubble');
  await get('Separate ranges per series').check();await dlg.getByText('Add series').click();
  await get('Series 2 name').fill('=E1');
  await get('Series 2 X values').fill('D2:D4');await get('Series 2 Y values').fill('E2:E4');
  await get('Series 2 sizes').fill('F2:F4');
  assert.equal(await dlg.locator('.plot-preview circle').count(),7);
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-pairs.png'});
  await ok();
  await open('A1:C5','doughnut');
  await get('Hole size').fill('48');await get('First slice angle').fill('30');
  assert.equal(await dlg.locator('.chart-slice').count(),8);
  await ok();
  const view=()=>run(()=>{
    const [scatter,bubble,rings]=current().plots;
    const pairs=plot=>plotData(current(),plot).series.map(s=>[s.name,s.xData,s.data,s.sizes||null]);
    const data=plotData(current(),scatter),svg=plotSVG(scatter,data);
    const filtered=plotData(current(),scatter,false,y=>y===2);
    return [pairs(scatter),pairs(bubble),svg.querySelector('.fit-caption').firstChild.textContent,
      svg.querySelectorAll('.smooth-scatter').length,filtered.series[1].xData,rings.angle,rings.hole,
      plotSVG(rings,plotData(current(),rings)).querySelectorAll('.chart-slice').length];
  });
  const expected=[
    [['Pony',[1,2,3,4],[5,8,11,14],null],['Guest',[7,8,9],[15,17,19],null]],
    [['Pony',[1,2,3,4],[5,8,11,14],[2,3,4,5]],['Mare',[7,8,9],[15,17,19],[4,7,19]]],
    'y = 2x + 1',2,[7,9],30,48,8
  ];
  assert.deepEqual(await view(),expected);
  const file=await exportFile('Excel workbook (.xlsx)'),zip=unzipSync(file);
  if(process.env.AUDIT_OUT)fs.writeFileSync(path.join(process.env.AUDIT_OUT,'Pairs.xlsx'),file);
  const xml=strFromU8(zip['xl/charts/chart1.xml']);
  assert.match(xml,/<c:scatterStyle val="smoothMarker"/);
  assert.match(xml,/!\$D\$2:\$D\$4/);
  assert.match(xml,/<c:v>Guest<\/c:v>/);
  await openFile('Pairs.xlsx',file);await p.waitForFunction(()=>book.name==='Pairs');
  assert.deepEqual(await run(()=>book.importWarnings||[]),[]);
  assert.deepEqual(await view(),expected);
  await run(()=>{select(1,0);shiftGrid('column',false)});
  assert.deepEqual(await view(),expected);
  await run(()=>writeCells(()=>set(2,0,'Filly')));
  assert.equal((await view())[0][0][0],'Filly');
  await press('Control+z');await press('Control+z');
  await run(()=>chartDialog(0));
  await dlg.locator('.pair-list button').first().click();
  assert.equal(await get('Series 1 name').inputValue(),'Guest');
  await ok();
  assert.deepEqual(await run(()=>plotData(current(),current().plots[0]).series.map(s=>[s.name,s.analysis?.caption])),
    [['Guest','y = 2x + 1']]);
  await press('Control+z');
  assert.deepEqual(await view(),expected);
  await run(()=>{select(0,0);shiftGrid('column',true)});
  assert.equal(await run(()=>current().plots[0].pairs.length),1);
  await press('Control+z');assert.deepEqual(await view(),expected);
});
