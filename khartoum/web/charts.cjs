const fs=require('node:fs');
require('./harness.cjs')('Chart creation, layout, export and editing',async({p,assert,run,press,go,menu,exportFile,openFile})=>{
  await run(()=>{
    const data=[['Month','Budget','Actual'],['Jan','40','42'],['Feb','53','55'],['Mar','36','-8'],['Apr','72','65']];
    for(const [y,row] of data.entries())row.push(y?'37':'Closing');
    loadBook({name:'Charts',index:0,sheets:[sheet("Barn's costs",data)]});
  });
  await go('A1:C5');await menu('Insert','Chart…');
  const dlg=p.locator('.chart-dialog'),frames=p.locator('.custom-chart');
  await dlg.locator('[aria-label="Chart type"]').selectOption('line');
  await dlg.locator('[aria-label="Chart title"]').fill('Revenue <cost> & tax');
  await dlg.locator('[aria-label="Color palette"]').selectOption('Marine');
  assert.equal(await dlg.locator('.plot-preview polyline').count(),2);
  await dlg.locator('.primary').click();
  assert.equal(await frames.count(),1);
  assert.deepEqual(await frames.locator('text.category').evaluateAll(nodes=>nodes.map(n=>n.firstChild.data)),['Jan','Feb','Mar','Apr']);
  assert.equal(await frames.locator('.plot-svg circle').count(),8);
  assert.equal(await frames.locator('cost').count(),0);
  assert.match(await frames.locator('svg.plot-svg').textContent(),/Revenue <cost> & tax/);
  const meta=()=>run(()=>current().plots[0]);
  const original=await meta();
  await frames.focus();await press('ArrowRight');await press('Shift+ArrowDown');
  assert.equal((await meta()).x,original.x+1);
  assert.equal((await meta()).height,original.height+20);
  await p.click('#undo');await p.click('#undo');assert.deepEqual(await meta(),original);
  async function drag(el,dx,dy){
    const {x,y,width,height}=await el.boundingBox();
    await p.mouse.move(x+width/2,y+height/2);
    await p.mouse.down();await p.mouse.move(x+width/2+dx,y+height/2+dy,{steps:6});await p.mouse.up();
  }
  await drag(frames.locator('.chart-grip'),216,31);
  assert.equal((await meta()).x,1);assert.equal((await meta()).y,6);
  await drag(frames.locator('.chart-resize'),85,35);
  assert.equal((await meta()).width,original.width+85);
  assert.equal((await meta()).height,original.height+35);
  await frames.hover();await frames.getByRole('button',{name:'Edit chart'}).click();
  await dlg.locator('[aria-label="Chart type"]').selectOption('area');
  await dlg.locator('.primary').click();
  assert.equal(await frames.locator('polygon').count(),2);
  await run(()=>writeCells(()=>set(1,2,'')));
  assert.equal(await frames.locator('polyline').count(),3);
  await p.click('#undo');assert.equal(await frames.locator('polyline').count(),2);
  for(const type of ['SVG','PNG']){
    await frames.hover();await frames.getByRole('button',{name:'Chart options'}).click();
    const pending=p.waitForEvent('download');
    await p.getByText('Download '+type,{exact:true}).click();
    const file=await pending,blob=fs.readFileSync(await file.path());
    if(type==='PNG')assert.equal(blob.readUInt32BE(16),2*(await meta()).width);
    else assert.match(blob.toString(),/Revenue &lt;cost&gt; &amp; tax/);
  }
  const result=await run(()=>plotKinds.map(([kind])=>{
    const p={...current().plots[0],kind,labels:true};
    if(kind==='scatter')p.category=false;
    if(kind==='stock')p.r=3;
    if(['waterfall','histogram','pareto','funnel'].includes(kind))p.r=1;
    validatePlot(p);
    const svg=plotSVG(p,plotData(current(),p));
    return [kind,svg.outerHTML.includes('NaN')||svg.outerHTML.includes('Infinity'),svg.querySelectorAll('title').length];
  }));
  for(const [kind,bad,count] of result){assert.ok(!bad&&count>0,kind)}
  await run(()=>{select(0,0);select(1,4,true);addChart('doughnut')});
  assert.equal(await frames.count(),2);
  assert.equal(await frames.nth(1).locator('.plot-svg circle').count(),4);
  const before=await run(()=>current().plots);
  const saved=await exportFile('Khartoum workbook');
  await run(()=>loadBook({name:'Blank',index:0,sheets:[sheet('First')]}));
  await openFile('Plots.khartoum',saved);await p.waitForFunction(()=>book.name==='Charts');
  assert.deepEqual(await run(()=>current().plots),before);
  assert.equal(await frames.count(),2);
  await run(()=>{select(0,2);shiftGrid('row',false)});
  assert.equal((await meta()).d,before[0].d+1);assert.equal((await meta()).y,before[0].y+1);
  await menu('View','Hide inserted charts');assert.equal(await frames.count(),0);
  await menu('View','Show inserted charts');assert.equal(await frames.count(),2);
  await frames.first().focus();await press('Delete');assert.equal(await frames.count(),1);
  await p.click('#undo');assert.equal(await frames.count(),2);
  await run(()=>{const s=sheet('Old',[['Years','Total'],['2025','30']]);s.plot={l:0,t:0,r:1,d:1,kind:'column'};loadBook({name:'Old',index:0,sheets:[s]})});
  assert.equal(await frames.count(),1);
});
