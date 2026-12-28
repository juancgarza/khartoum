'use strict';
const fs=require('node:fs'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Grouped Excel sparklines, edits, PDF and XLSX',async({p,assert,run,go,menu,press,exportFile,openFile})=>{
  const shot=async name=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-spark-'+name+'.png'})};
  await run(()=>{
    const s=sheet("D'Art",[
      ['Day','46000','46001','46002','46010','46011','46012','Trend','Wins','Change'],
      ['North','10','12','-4','15','7','19'],
      ['South','5','4','-12','7','1','11'],
      ['West','20','','-5','33','19','24'],
      ['Central','6','9','20','13','0','-11'],
      ['East','-2','10','3','20','8','25'],
      ['Coast','10','7','23','34','12','39'],
    ]);
    s.widths={0:121,7:148,8:148,9:148};s.heights={0:34};
    for(let x=0;x<10;x++){
      if(x>0&&x<7){s.styles[ref(x,0)]={numFmt:'mmm d'};s.widths[x]=82}
      s.styles[ref(x,0)]={...s.styles[ref(x,0)],bg:x>=7?'#a51136':'#311b29',color:'white',bold:true,align:'center'};
      for(let y=1;y<7;y++){
        s.heights[y]=49;
        s.styles[ref(x,y)]={bg:y%2?'#fffaf6':'#f2ebea',color:'#3b2730',align:x?'center':'left',bold:!x};
      }
    }
    loadBook({name:'Points',index:0,sheets:[s]});
  });
  const svg=address=>p.locator('#cell-'+address+' .spark-drawing');
  const form=p.locator('dialog.spark-panel');
  const field=name=>form.getByLabel(name,{exact:true});
  const submit=async()=>{
    await form.locator('button.primary').click();
    assert.equal(await form.count(),0,await form.count()?await form.locator('.problem').textContent():'');
  };
  const insert=async(kind,location)=>{
    await go('B2:G6');await menu('Insert','Sparklines…');
    await field('Sparkline type').selectOption(kind);
    await field('Sparkline location').fill(location);
    await field('Sparkline location').blur();
    assert.equal(await form.locator('svg.spark-drawing').count(),3);
  };
  await insert('line','H2:H6');
  await field('High point').check();await field('First point').check();
  await field('Markers').check();await form.locator('summary').click();
  await field('Minimum').selectOption('group');
  await field('Maximum').selectOption('group');
  await field('Show axis').check();
  await field('Date axis').fill('B1:G1');await field('Date axis').blur();
  await shot('dialog');await submit();
  assert.equal(await svg('H2').locator('circle').count(),6);
  assert.equal(await svg('H4').locator('circle').count(),5);
  assert.equal((await svg('H4').locator('path').getAttribute('d')).match(/M/g).length,2);
  assert.equal(await svg('H2').locator('line').count(),1);
  assert.match(await svg('H2').getAttribute('aria-label'),/Low -4 · High 19/);
  const linePath=()=>svg('H2').locator('path').getAttribute('d'),initial=await linePath();
  await run(()=>writeCells(()=>set(4,3,'180')));assert.notEqual(await linePath(),initial);
  await press('Control+z');assert.equal(await linePath(),initial);
  await go('H2');await menu('Insert','Edit sparklines…');
  assert.equal(await field('Sparkline data').inputValue(),'B2:G6');
  await form.locator('summary').click();await field('Empty cells').selectOption('span');
  await submit();assert.equal((await svg('H4').locator('path').getAttribute('d')).match(/M/g).length,1);
  await run(()=>fillRange([7,5,7,5],[7,5,7,6]));
  assert.equal(await svg('H7').count(),1);
  assert.equal(await run(()=>sparkAt(7,6).item.data),"'D''Art'!B7:G7");
  await insert('stacked','I2');await submit();
  await insert('column','J2');await form.locator('summary').click();
  await field('Maximum').selectOption('custom');
  await field('Maximum value').fill('40');await field('Maximum value').blur();await submit();
  for(const x of [8,9])await run(x=>{
    select(x,5);const clip=captureRange();select(x,6);pasteCells('all',clip);
  },x);
  const summary=()=>run(()=>current().sparklines.map(g=>[g.kind,g.series.length,g.minAxisType,g.maxAxisType]));
  const before=[['line',6,'group','group'],['stacked',6,'individual','individual'],['column',6,'individual','custom']];
  assert.deepEqual(await summary(),before);
  assert.equal(await svg('J7').count(),1);assert.equal(await svg('I7').count(),1);
  await run(()=>{select(7,1);writeCells(()=>set(7,1,'=B2'))});
  assert.equal(await run(()=>numberAt(7,1)),10);assert.equal(await svg('H2').count(),1);
  await press('Control+z');
  await run(()=>{select(7,1);const clip=captureRange(true);select(7,8);pasteCells('all',clip)});
  assert.equal(await svg('H9').count(),1);assert.equal(await svg('H2').count(),0);
  await press('Control+z');assert.equal(await svg('H2').count(),1);
  await go('H2:H7');await menu('Insert','Ungroup sparklines');
  assert.equal((await summary()).length,8);
  await menu('Insert','Group sparklines');assert.equal((await summary()).length,3);
  await press('Control+z');await press('Control+z');
  await go('I2');await menu('Insert','Clear selected sparklines');
  assert.equal(await svg('I2').count(),0);assert.equal(await svg('I3').count(),1);
  await press('Control+z');
  await run(()=>{select(0,0);shiftGrid('column',false)});
  assert.deepEqual(await run(()=>[sparkAt(8,1).item.data,sparkAt(8,1).group.dates]),["'D''Art'!C2:H2","'D''Art'!C1:H1"]);
  await press('Control+z');
  await run(()=>{select(7,1);shiftGrid('column',true)});
  assert.equal(await svg('H2').getAttribute('data-type'),'stacked');await press('Control+z');
  const verify=async()=>{
    assert.deepEqual(await summary(),before);
    assert.equal(await run(()=>current().sparklines[0].dates),"'D''Art'!B1:G1");
    assert.equal(await run(()=>current().sparklines[2].manualMax),40);
    assert.equal(await run(()=>renderPaper(printPlan('sheet',printPreferences(current())),0).querySelectorAll('.spark-drawing').length),18);
    assert.equal(await p.locator('#grid .spark-drawing').count(),18);
    assert.deepEqual(await run(()=>[usedBounds().x,raw(9,6),numberAt(1,1)]),[9,'',10]);
  };
  await run(()=>{select(0,0);$('toast').hidden=true});
  await shot('sheet');await verify();
  await press('Control+p');
  await p.getByRole('dialog',{name:'Print preview'}).waitFor();
  assert.equal(await p.locator('.paper-page .spark-drawing').count(),18);
  const pdf=await p.pdf({preferCSSPageSize:true,printBackground:true});
  await p.waitForFunction(()=>!document.querySelector('#printout'));
  assert.equal(pdf.subarray(0,5).toString(),'%PDF-');
  if(process.env.SHOTS)fs.writeFileSync('/tmp/kh-spark.pdf',pdf);
  await press('Escape');
  await run(()=>change(()=>current().hiddenCols=[2]));
  assert.equal(await svg('H2').locator('circle').count(),5);await press('Control+z');
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.SPARK_FIXTURE)fs.writeFileSync(process.env.SPARK_FIXTURE,bytes);
  const xml=strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  assert.match(xml,/x14:sparklineGroups/);assert.match(xml,/xm:sqref/);
  assert.equal((xml.match(/<x14:sparkline>/g)||[]).length,18);
  assert.match(xml,/maxAxisType="custom"/);assert.match(xml,/displayXAxis="1"/);
  await openFile('Trend report.xlsx',bytes);await p.waitForFunction(()=>book.name==='Trend report');
  await verify();await shot('reopened');
  await run(()=>{const s=current();change(()=>{model.renameSheet(0,'Input data');s.name='Input data';refreshFormulas()})});
  assert.deepEqual(await run(()=>[sparkAt(7,1).item.data,sparkAt(7,1).group.dates]),["'Input data'!B2:G2","'Input data'!B1:G1"]);
  await run(()=>add(duplicateTableSheet(current(),'New sheet')));
  assert.equal(await run(()=>sparkAt(7,1).item.data),"'New sheet'!B2:G2");
  await run(()=>{
    const s=sheet('Trend',[['Recap']]);add(s);
    const series=sparkSeries("'Input data'!B2:G6",'B3',true);
    sparkEdit(sparkGroup({series,displayHidden:true}),null);
    select(0,0);
  });
  assert.equal(await run(()=>usedBounds().y),2);assert.equal(await svg('G3').count(),1);
  await run(()=>{switchTo(0);select(0,0);shiftGrid('row',false,1);switchTo(2)});
  assert.equal(await run(()=>sparkAt(1,2).item.data),"'Input data'!B3:B7");
  await assert.rejects(run(()=>sparkSeries('B1:G6','I1:I2',false)),/destinations/);
  await assert.rejects(run(()=>checkSparkGroup(sparkGroup({series:[{address:'F1',data:'B2:G6'}]}),current().name)),/single row/);
  await assert.rejects(run(()=>checkSparkGroup(sparkGroup({series:[{address:'F1',data:'B2:G2'}],dates:'A1:A2'}),current().name)),/one date/);
  await p.setViewportSize({width:390,height:844});
  await run(()=>{select(1,2);sparkDialog()});
  await form.locator('summary').click();await shot('mobile');
  assert(await form.evaluate(el=>el.scrollWidth<=el.clientWidth&&el.getBoundingClientRect().right<=innerWidth));
});
