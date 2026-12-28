'use strict';
const fs=require('node:fs'),{unzipSync,strFromU8}=require('fflate');
const {spawnSync}=require('node:child_process');
require('./harness.cjs')('Standalone chart sheets, F11, move and copy, chart data and printing',
async({p,run,assert,go,menu,press,exportFile,openFile})=>{
  const stage=p.locator('#chartStage');
  const shot=async name=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-chart-sheet-'+name+'.png'})};
  const live=()=>run(()=>plotData(current(),current().plots[0]).series.map(s=>s.data));
  const status=()=>run(()=>[book.index,book.sheets.length,current().name,!!current().chartSheet,!!current().plots?.length]);
  const move=p.getByRole('dialog',{name:'Move chart',exact:true});
  const place=move.getByLabel('Place on sheet'),button=name=>stage.getByRole('button',{name,exact:true});
  const table=[[35,67,55],[15,44,57]];
  await run(()=>{
    const s=sheet("Barn's sales",[["Ledger"],[],['','Price','Q1','Q2'],['','East','35','15'],
      ['','West','67','44'],['','Central','=C4+20','57']]);
    loadBook({name:'Calendar',index:0,sheets:[s]});
    $('toast').hidden=true;
  });
  await go('C4');await press('F11');
  assert.deepEqual(await status(),[1,2,'Chart1',true,true]);
  assert.deepEqual(await live(),table);assert(await stage.isVisible());
  assert.equal(await stage.locator('.chart-page-source').textContent(),"'Barn''s sales'!B3:D6");
  assert.equal(await run(()=>document.activeElement.id),'chartStage');
  await press('Enter');
  const chart=p.locator('dialog.chart-dialog');
  await chart.getByLabel('Chart title').fill('Regional sales');
  await chart.getByLabel('Chart type').selectOption('line');
  await chart.getByLabel('Data labels',{exact:true}).check();
  await chart.getByRole('button',{name:'Save chart'}).click();
  assert.equal(await stage.locator('.plot-svg').count(),1);
  await shot('wide');
  await p.setViewportSize({width:390,height:844});
  await p.waitForFunction(()=>+$('chartStage').querySelector('svg.plot-svg').getAttribute('width')<410);
  await shot('phone');assert(await stage.evaluate(x=>x.scrollWidth===x.clientWidth));
  assert(await stage.evaluate(el=>{
    const boxes=Array.from(el.querySelectorAll('.point-label'),n=>n.getBoundingClientRect());
    return boxes.length===6&&boxes.every((a,i)=>boxes.slice(i+1).every(b=>
      a.bottom<=b.top||a.top>=b.bottom||a.left>=b.right||a.right<=b.left));
  }));
  await p.setViewportSize({width:1320,height:884});
  await stage.locator('.chart-page-source').click();
  assert.deepEqual(await run(()=>[book.index,rect()]),[0,[1,2,3,5]]);
  await go('C4');await press('8');await press('0');await press('Enter');
  await press('Control+PageDown');
  assert.deepEqual(await live(),[[80,67,100],table[1]]);
  assert.deepEqual(await run(()=>{
    const pref=printPreferences(current()),plan=printPlan('sheet',pref),page=renderPaper(plan,0);
    return [plan.pages.length,page.querySelectorAll('table').length,page.querySelectorAll('svg.plot-svg').length,
      printPlan('all',{...pref,charts:false}).pages.length];
  }),[1,0,1,1]);
  const pdf=await p.pdf({preferCSSPageSize:true,printBackground:true});
  if(process.env.SHOTS)fs.writeFileSync('/tmp/kh-chart-sheet.pdf',pdf);
  const out=spawnSync('pdftotext',['-layout','-','-'],{input:pdf});
  if(!out.error){
    assert.equal(out.status,0);const text=out.stdout.toString();
    assert.match(text,/Regional sales/);assert.match(text,/East/);assert.doesNotMatch(text,/Ledger/);
    assert.equal(text.split('\f').filter(x=>x.trim()).length,1);
  }
  await p.waitForFunction(()=>!document.querySelector('#printout'));
  await run(()=>change(()=>{
    current().tabColor='#803141';current().page={headers:{oddHeader:'&L&F&C&A&R&P'}};
  },true));
  const file=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Chart-Sheet.xlsx',file);
  const parts=unzipSync(file),xml=name=>strFromU8(parts[name]);
  assert(!parts['xl/worksheets/sheet2.xml']);
  assert.match(xml('xl/_rels/workbook.xml.rels'),/relationships\/chartsheet/);
  assert.match(xml('xl/chartsheets/sheet2.xml'),/<drawing\b[^>]* r:id=/);
  assert.match(xml('xl/drawings/drawing2.xml'),/xdr:absoluteAnchor/);
  assert.match(xml('xl/charts/chart101.xml'),/'Barn''s sales'!\$C\$4:\$C\$6/);
  await openFile('Separate.xlsx',file);await p.waitForFunction(()=>book.name==='Separate');
  assert.deepEqual(await run(()=>book.importWarnings||[]),[]);
  assert.deepEqual(await status(),[1,2,'Chart1',true,true]);
  assert.equal(await run(()=>current().page.headers.oddHeader),'&L&F&C&A&R&P');
  assert.equal((await run(()=>current().tabColor)).toLowerCase(),'#803141');
  assert.deepEqual(await live(),[[80,67,100],table[1]]);
  await button('Move chart').click();
  await place.selectOption('0');await move.getByLabel('Anchor cell').fill('F3');
  await move.getByLabel('Keep the original chart').check();
  await move.getByRole('button',{name:'Copy'}).click();
  assert.deepEqual(await status(),[0,2,"Barn's sales",false,true]);
  assert.equal(await run(()=>current().plots[0].x),5);
  await p.locator('#tabs [data-sheet="1"]').click();
  await button('Move chart').click();await place.selectOption('0');await move.getByLabel('Anchor cell').fill('B9');
  await move.getByRole('button',{name:'Move'}).click();
  assert.deepEqual(await status(),[0,1,"Barn's sales",false,true]);
  assert.equal(await run(()=>current().plots.length),2);
  await run(()=>focusGrid());await press('Control+z');
  assert.deepEqual(await status(),[1,2,'Chart1',true,true]);
  await run(()=>focusGrid());await press('Control+PageUp');
  await go('B3:D6');await press('Alt+F1');
  assert.equal(await p.locator('.custom-chart').count(),2);
  const frame=p.locator('.custom-chart').last();
  await frame.getByRole('button',{name:'Chart options'}).click();
  await p.getByText('Move chart…',{exact:true}).click();
  await place.selectOption('-2');await move.getByLabel('New sheet name').fill('Report');
  await move.getByRole('button',{name:'Move'}).click();
  assert.deepEqual(await status(),[2,3,'Report',true,true]);
  assert.deepEqual(await live(),[[80,67,100],table[1]]);
  await run(()=>writeCells(()=>set(0,0,'Visible note')));
  assert.equal(await run(()=>!!current().chartSheet),false);
  assert(await p.locator('#grid').isVisible());
  await run(()=>focusGrid());await press('Control+z');assert(await stage.isVisible());
  await button('Chart options').click();await p.getByText('Show as worksheet',{exact:true}).click();
  assert.deepEqual(await status(),[2,3,'Report',false,true]);
  await run(()=>switchTo(0));await go('B3:C6');await menu('Insert','New chart sheet');
  assert.deepEqual(await status(),[3,4,'Chart2',true,true]);
  await button('Edit chart').click();
  await chart.getByLabel('Chart type').selectOption('waterfall');
  await chart.getByRole('button',{name:'Save chart'}).click();
  await run(()=>change(()=>{
    current().protection={sheet:true,objects:true};current().zoom=125;
  },true));
  const extra=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Modern-Sheet.xlsx',extra);
  await openFile('Protected.xlsx',extra);await p.waitForFunction(()=>book.name==='Protected');
  assert.deepEqual(await run(()=>[current().chartSheet,current().plots[0].kind,current().protection.objects,current().zoom]),
    [true,'waterfall',true,125]);
});
