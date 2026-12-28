'use strict';
const path=require('node:path'),fs=require('node:fs');
const {unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Editable modern charts, interval boundaries, quartiles and multilevel categories',
async({p,run,assert,go,menu,press,exportFile,openFile})=>{
  await run(()=>{
    const flows=[['Opening',42],['Ticketing',18],['Catering',8],['Payroll',-20],['Rent',-10],['Closing',38]];
    const issues=[['Rain',9],['Training',6],['Rain',8],['Shoes',3],['Traffic',14],['Shoes',5]];
    const groups=[['Web','Online',23],['','Partners',17],['','Email',12],['Venues','North',20],['','West',13],['','East',10],['Stores','London',11],['','Paris',7]];
    const sales=[['Visits',2200],['Bookings',1450],['Qualified',890],['Paid',680],['Returning',335]];
    const table=[['Source','Change','','Wait','','Delay','Minutes','','Morning','Noon','Evening','','Stage','Visitors','','Group','Channel','Tickets']];
    for(let i=0;i<10;i++)table.push([
      ...(flows[i]||['','']),'',i+1,'',...(issues[i]||['','']),'',
      [12,14,17,18,19,20,20,21,24,37][i],[22,24,27,28,29,30,32,34,35,36][i],
      [12,13,19,20,22,28,30,31,33,34][i],'',...(sales[i]||['','']),'',...(groups[i]||['','',''])
    ].map(String));
    loadBook({name:'At the track',index:0,sheets:[sheet('Report',table)]});
  });
  const dlg=p.locator('.chart-dialog'),get=name=>dlg.getByLabel(name,{exact:true});
  const choose=(name,value)=>get(name).selectOption(value);
  const open=async(range,kind,title)=>{
    await go(range);await menu('Insert','Chart…');
    await choose('Chart type',kind);await get('Chart title').fill(title);
  };
  const apply=async()=>{
    assert.equal(await dlg.locator('.problem').textContent(),'');
    await dlg.locator('button.primary').click();
    assert.equal(await dlg.count(),0);
  };
  const shots=async(name)=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-modern-'+name+'.png'})};
  await open('A1:B7','waterfall','Cash bridge');
  await get('Total positions').fill('1,8');
  assert.match(await dlg.locator('.problem').textContent(),/1 to 6/);
  await get('Total positions').fill('1, 6');
  assert.equal(await dlg.locator('.waterfall-column').count(),6);
  await apply();
  await open('D1:D11','histogram','Wait in minutes');
  await choose('Group by','width');
  await get('Bin width').fill('2');
  await get('Underflow').fill('2');await get('Overflow').fill('8');
  await get('Data labels').check();
  await shots('bins');
  await p.setViewportSize({width:390,height:844});
  assert.ok(await dlg.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  await shots('mobile');
  await p.setViewportSize({width:1320,height:884});
  await apply();
  await open('F1:G7','pareto','Where the time goes');
  await choose('Group by','category');
  await get('Data labels').check();await apply();
  await open('I1:K11','boxWhisker','Daily attendance');
  await choose('Quartile calculation','inclusive');
  await get('Mean line').check();await get('Inner points').check();
  await choose('Color palette','Stable');
  await apply();
  await open('M1:N6','funnel','From visit to return');
  await choose('Color palette','Marine');
  await apply();
  for(const [kind,name] of [['treemap','Tickets by channel'],['sunburst','Tickets by group']]){
    await open('P1:R9',kind,name);
    if(kind==='treemap')await choose('Label content','both');
    else await choose('Color palette','Orchard');
    await apply();
  }
  const shapes=()=>run(()=>{
    const s=current();
    return s.plots.map(plot=>{
      const data=plotData(s,plot),svg=plotSVG(plot,data);
      if(/NaN|undefined|Infinity/.test(svg.outerHTML))throw Error('Invalid geometry on '+plot.kind);
      return [plot.kind,svg.querySelectorAll('.waterfall-column,.histogram-bin,.quartile-box,.funnel-step,.treemap-cell,.sunburst-segment').length];
    });
  });
  const expected=[['waterfall',6],['histogram',5],['pareto',4],['boxWhisker',3],['funnel',5],['treemap',8],['sunburst',11]];
  assert.deepEqual(await shapes(),expected);
  const details=await run(()=>{
    const s=current(),[w,h,p,b,,t]=s.plots;
    const graphic=plotSVG(b,plotData(s,b));
    const filtered=plotData(s,t,false,y=>y===1);
    const grouped=chartBins(p,plotData(s,p));
    const boundary=values=>histogramIntervals(values,{mode:'count',count:5,underflow:2,overflow:8,closed:'l'}).map(row=>row.value);
    return [
      waterfallPoints(w,plotData(s,w)).map(r=>[r.start,r.end]),
      waterfallPoints(w,plotData(s,w,false,y=>y===2)).at(-1).total,
      chartBins(h,plotData(s,h)).map(r=>r.value),boundary([1,2,3,4,5,6,7,8,9,10]),
      grouped.map(r=>r.value),grouped.at(-1).fraction,
      boxStatistics([1,2,3,4,5]).q1,boxStatistics([1,2,3,4,5],true).q1,graphic.querySelectorAll('.box-outlier').length,
      graphic.querySelectorAll('.mean-line').length,filtered.paths[0],chartTree(filtered).size,
      histogramIntervals([6,6,6],{mode:'auto'}).map(r=>r.value)
    ];
  });
  assert.deepEqual(details,[
    [[0,42],[42,60],[60,68],[68,48],[48,38],[0,38]],true,[2,2,2,2,2],[1,2,2,2,3],
    [17,14,8,6],1,1.5,2,1,1,['Web','Partners'],90,[3]
  ]);
  if(process.env.SHOTS){
    await run(()=>{
      const host=element('div');
      host.id='previewSet';
      host.style.cssText='position:fixed;inset:0;display:grid;grid-template-columns:repeat(2,510px);gap:12px;padding:12px;background:#272428;z-index:99999;align-content:start';
      for(const plot of current().plots)host.append(plotSVG(plot,plotData(current(),plot),510,256));
      document.body.append(host);
    });
    await p.setViewportSize({width:1056,height:1084});
    await shots('all');await run(()=>document.querySelector('#previewSet').remove());
    await p.setViewportSize({width:1320,height:884});
  }
  await run(()=>writeCells(()=>set(17,1,'91')));
  assert.equal(await run(()=>chartTree(plotData(current(),current().plots[5])).size),181);
  await press('Control+z');
  assert.equal(await run(()=>chartTree(plotData(current(),current().plots[5])).size),113);
  await run(()=>chartDialog(0));
  await get('Connector lines').uncheck();await apply();
  assert.equal(await run(()=>current().plots[0].modern.connectors),false);
  const file=await exportFile('Excel workbook (.xlsx)'),zip=unzipSync(file);
  if(process.env.AUDIT_OUT)fs.writeFileSync(path.join(process.env.AUDIT_OUT,'ChartEx.xlsx'),file);
  const parts=Object.keys(zip).filter(n=>n.includes('/chartEx'));
  assert.equal(parts.length,7);
  assert.match(strFromU8(zip[parts[0]]),/<cx:subtotals>/);
  assert.match(strFromU8(zip[parts[1]]),/<cx:binSize>2<\/cx:binSize>/);
  assert.match(strFromU8(zip[parts[2]]),/layoutId="paretoLine"/);
  assert.match(strFromU8(zip[parts[3]]),/quartileMethod="inclusive"/);
  for(let i=1;i<=7;i++){
    const png=zip['xl/media/chartPreview'+i+'.png'];
    assert.ok(png.length>2500&&png[0]===137,'Missing fallback image '+i);
  }
  await openFile('ChartEx.xlsx',file);await p.waitForFunction(()=>book.name==='ChartEx');
  assert.deepEqual(await run(()=>book.importWarnings||[]),[]);
  assert.deepEqual(await shapes(),expected);
  const saved=await run(()=>current().plots.map(p=>p.modern));
  assert.equal(saved[0].connectors,false);
  assert.deepEqual(saved[0].totals,[0,5]);
  assert.equal(saved[1].width,2);assert.equal(saved[1].overflow,8);
  assert.equal(saved[2].mode,'category');
  assert.equal(saved[3].inner,true);assert.equal(saved[3].quartile,'inclusive');
  assert.equal(saved[5].labelValue,true);
  await run(()=>{select(0,3);shiftGrid('row',false)});
  assert.deepEqual(await run(()=>current().plots[0].modern.totals),[0,6]);
  await run(()=>{select(0,7);shiftGrid('row',true)});
  assert.deepEqual(await run(()=>current().plots[0].modern.totals),[0]);
  await press('Control+z');await press('Control+z');
  assert.deepEqual(await run(()=>current().plots[0].modern.totals),[0,5]);
  await run(()=>writeCells(()=>set(17,1,'91')));
  assert.equal(await run(()=>chartTree(plotData(current(),current().plots[5])).size),181);
});
