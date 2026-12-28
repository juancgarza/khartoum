'use strict';
const fs=require('node:fs');
const {unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Quick Analysis with live previews, guarded writes, pivots, charts and XLSX',async({p,assert,run,press,go,menu,exportFile,openFile})=>{
  await p.waitForFunction(()=>window.khartoumReady);
  const shot=async name=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-quick-'+name+'.png'})};
  const dlg=p.getByRole('dialog',{name:'Quick Analysis'});
  const button=p.locator('#quickAnalysis'),output=dlg.getByLabel('Output',{exact:true});
  const tab=name=>dlg.getByRole('tab',{name,exact:true}).click();
  const option=name=>dlg.getByRole('button',{name,exact:true}).click();
  const field=name=>dlg.getByLabel(name,{exact:true});
  const values=()=>dlg.locator('.quick-values strong').allTextContents();
  const info=()=>dlg.locator('.quick-info').innerText();
  const good=async()=>{assert.equal(await dlg.locator('.problem').textContent(),'');assert(await dlg.locator('.primary').isEnabled())};
  const apply=async()=>{
    await good();await dlg.locator('.primary').click();
    if(await dlg.isVisible())assert.equal(await dlg.locator('.problem').textContent(),'');
    await dlg.waitFor({state:'hidden'});
  };
  const cancel=async()=>{await press('Escape');await dlg.waitFor({state:'hidden'})};
  const show=async address=>{await go(address);await button.click();await dlg.waitFor()};
  const guide=fs.readFileSync(require('node:path').join(__dirname,'../docs/excel.md'),'utf8');
  const ledger=guide.match(/## Quick Analysis[^]*?```text\n([^]+?)\n```/)[1];
  const sample=()=>run(input=>{
    loadBook({name:'Weekend',index:0,sheets:[sheet('Box office'),sheet('Other')]});
    select(0,0);pasteExternal(input);select(0,0);
    undo.length=redo.length=0;updateUndo();
  },ledger);
  await sample();assert(await button.isHidden());
  await go('A1:D7');assert(await button.isVisible());await shot('start');
  const original=await run(()=>serializeBook());
  await press('Control+q');await dlg.waitFor();await good();
  assert(await field('Headers').isChecked());assert(await field('Row labels').isChecked());
  assert.match(await info(),/^B2:D7/);
  assert.equal(await dlg.locator('.quick-grid > div').count(),28);
  assert.equal(await dlg.locator('.quick-grid > div.amount').count(),18);
  assert.match(await dlg.locator('.quick-grid').innerText(),/245/);
  await shot('format');
  for(const label of ['Color scale','Icons','Above average','Top 10%','Duplicates']){
    await option(label);await good();
    if(label==='Icons')assert.equal(await dlg.locator('.rule-icon').count(),18);
  }
  await tab('Charts');
  for(const name of ['Column','Line','Bar','Area','Stacked','Pie']){
    await option(name);await good();assert.equal(await dlg.locator('.quick-preview>svg').count(),1);
    if(name==='Line')await shot('chart');
  }
  await tab('Totals');await good();await shot('totals');
  assert.deepEqual(await values(),['790','1055','695']);
  await option('Count');assert.deepEqual(await values(),['6','6','6']);
  await option('Average');assert(Math.abs(parseFloat((await values())[2])-695/6)<1e-7);
  await option('% of total');assert.deepEqual(await values(),['31.1%','41.5%','27.4%']);
  await output.selectOption('right');await option('Running total');await good();
  assert.deepEqual(await values(),['575','1140','1500','1890','2250','2540']);
  await tab('Sparklines');await good();await shot('sparks');
  assert.equal(await dlg.locator('.quick-sparks svg').count(),4);
  await tab('Tables');await good();await option('PivotTable');await good();await shot('pivot');
  assert((await dlg.locator('.summary-sample').textContent()).includes('695'));
  await cancel();assert.equal(await run(()=>serializeBook()),original);assert.equal(await run(()=>undo.length),0);
  await show('A1:D7');await option('Color scale');await apply();
  assert.equal(await run(()=>current().rules[0].rule.type),'ColorScale');
  await show('A1:D7');await tab('Totals');await option('% of total');await apply();
  assert.deepEqual(await run(()=>[raw(1,7),raw(3,7),sheetCellStyle(current(),1,7).numFmt]),
    ['=SUM(B2:B7)/SUM($B$2:$D$7)','=SUM(D2:D7)/SUM($B$2:$D$7)','0.0%']);
  assert.equal(await run(()=>undo.length),2);
  await p.click('#undo');assert.equal(await run(()=>raw(1,7)),'');
  await p.click('#redo');assert(Math.abs(await run(()=>numberAt(1,7))-790/2540)<1e-12);
  await show('A1:D7');await tab('Totals');
  assert.match(await dlg.locator('.problem').textContent(),/B8/);assert(await dlg.locator('.primary').isDisabled());
  await output.selectOption('right');await option('Running total');await good();await cancel();
  await show('A1:D7');await tab('Sparklines');await option('Column');await apply();
  assert.equal(await run(()=>sparkAt(4,6).group.series.length),6);
  await show('A1:D7');await tab('Charts');await option('Line');await apply();
  assert.deepEqual(await run(()=>plotData(current(),current().plots[0]).series.map(g=>g.name)),['Friday','Saturday','Sunday']);
  await show('A1:D7');await tab('Tables');await apply();
  assert.deepEqual(await run(()=>current().tables[0].range),[0,0,3,6]);
  await go('B2');await menu('Data','Quick Analysis…');await dlg.waitFor();
  await tab('Tables');await good();assert.match(await info(),/New worksheet/);
  await field('Values').selectOption('2');await apply();
  assert.deepEqual(await run(()=>[book.index,current().pivotViews[0].values[0].field,numberAt(1,5)]),[2,'Saturday',1055]);
  assert.deepEqual(await run(()=>[numberAt(1,1),numberAt(1,2)]),[395,390]);
  const xlsx=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Quick.xlsx',xlsx);
  const parts=unzipSync(xlsx);
  assert.match(strFromU8(parts['xl/worksheets/sheet1.xml']),/conditionalFormatting/);
  assert(parts['xl/tables/table1.xml']);assert(parts['xl/charts/chart1.xml']);assert(parts['xl/pivotTables/pivotTable1.xml']);
  await openFile('Quick.xlsx',xlsx);await p.waitForFunction(()=>book.name.startsWith('Quick'));
  assert.deepEqual(await run(()=>[book.sheets[0].rules.length,book.sheets[0].sparklines[0].series.length,
    book.sheets[0].plots[0].kind,book.sheets[2].pivotViews[0].values[0].field]),[1,6,'line','Saturday']);
  await run(()=>{switchTo(0);writeCells(()=>set(2,1,'345'))});
  assert(Math.abs(await run(()=>numberAt(1,7))-790/2640)<1e-12);
  assert.equal(await run(()=>model.getCell(2,6,2).text),'1155');

  await sample();await go('A1:D7');
  const target=await run(()=>cell(2,3).id);
  await p.locator('[id="'+target+'"]').click({button:'right'});
  await p.locator('#menu').getByRole('button',{name:'Quick Analysis…'}).click();await good();await cancel();
  await press('F1');await p.getByLabel('Find command').fill('Quick Analysis');await press('Enter');
  await good();await press('ArrowRight');
  assert.equal(await dlg.getByRole('tab',{selected:true}).innerText(),'Charts');
  await press('End');assert.equal(await dlg.getByRole('tab',{selected:true}).innerText(),'Sparklines');await cancel();
  await show('A1:D7');await tab('Totals');await apply();
  await go('B6');await p.keyboard.type('130');await press('Enter');
  assert.deepEqual(await run(()=>[numberAt(1,7),numberAt(2,7),numberAt(3,7)]),[800,1065,695]);
  await p.click('#undo');await p.click('#undo');
  assert.deepEqual(await run(()=>[numberAt(1,5),raw(1,7)]),[120,'']);
  await run(()=>change(()=>current().hiddenRows=[2]));
  await show('A1:D7');await tab('Totals');assert(await field('Visible rows only').isChecked());
  assert.deepEqual(await values(),['630','780','565']);await apply();
  assert.deepEqual(await run(()=>[raw(1,7),numberAt(1,7)]),['=SUBTOTAL(109,B2:B7)',630]);
  await run(()=>change(()=>current().hiddenRows=[]));assert.equal(await run(()=>numberAt(1,7)),790);

  // A destination outside the first five shown still blocks the whole write.
  await sample();await run(()=>writeCells(()=>{set(0,7,'Last');set(1,7,'100');set(4,6,'keep')}));
  await show('A1:D8');await tab('Totals');await output.selectOption('right');
  assert.match(await dlg.locator('.problem').textContent(),/E7/);await cancel();
  assert.deepEqual(await run(()=>[raw(4,1),raw(4,6)]),['','keep']);
  await run(()=>{current().protection={sheet:true};render()});
  await show('A1:D8');await tab('Totals');assert.match(await dlg.locator('.problem').textContent(),/locked/);await cancel();
  await run(()=>{delete current().protection;selectAllSheets();focusGrid()});
  assert(await button.isHidden());await press('Control+q');assert(await dlg.isHidden());
  assert.match(await p.locator('#toast').innerText(),/Ungroup/);
  await sample();await go('B2:B7');await run(()=>{book.r1c1=true;highlight()});
  await button.click();await tab('Totals');assert.deepEqual(await values(),['790']);
  assert.match(await dlg.locator('.quick-values code').innerText(),/^=SUM\(R\[-6\]C:R\[-1\]C\)$/);await cancel();
  await run(()=>{book.r1c1=false;highlight()});
  await show('B2:D2');await tab('Totals');assert.equal(await output.inputValue(),'right');
  assert.deepEqual(await values(),['575']);await apply();
  assert.equal(await run(()=>raw(4,1)),'=SUM(B2:D2)');
  await run(()=>loadBook({name:'Plain',index:0,sheets:[sheet('Numbers',[['5','6'],['7','8'],['9','10']])]}));
  await show('A1:B3');await tab('Tables');assert(!(await field('Headers').isChecked()));await apply();
  assert.deepEqual(await run(()=>[raw(0,0),raw(1,3),current().tables[0].range]),['Column1','10',[0,0,1,3]]);
  await sample();
  for(const width of [390,320]){
    await p.setViewportSize({width,height:732});await show('A1:D7');
    for(const label of ['Formatting','Charts','Totals','Tables','Sparklines']){
      await tab(label);if(label==='Tables')await option('PivotTable');
      await good();
      assert(await dlg.evaluate(el=>el.scrollWidth<=el.clientWidth+1),label+' overflows at '+width);
      if(width===390&&label!=='Sparklines')await shot('phone-'+label);
    }
    await cancel();
  }
});
