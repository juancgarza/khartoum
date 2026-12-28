'use strict';
const fs=require('node:fs'),{strFromU8,unzipSync}=require('fflate');
require('./harness.cjs')('Chart print settings, saved areas and page breaks',async({p,run,press,assert,exportFile,openFile})=>{
  await run(()=>{
    const s=sheet('Report',[['Month','Tickets'],['May','29'],['June','48'],['July','36']]);
    s.widths=Object.fromEntries(seq(6).map(i=>[i,100]));
    s.heights=Object.fromEntries(seq(17).map(i=>[i,30]));
    s.page={areas:[[0,0,5,16]],rows:[0,0],columns:[0,0],rowBreaks:[6],colBreaks:[3]};
    s.print={fit:'actual'};
    const spec={...defaultPlot,x:1,y:2,dx:8,dy:9,width:350,height:205,l:0,t:0,r:1,d:3,legend:false};
    s.plots=[{...spec,title:'Ticket sales'},{...spec,kind:'funnel',print:false,hidden:true,objectName:'Private funnel',title:'Weekly sales'},
      {...spec,x:8,y:19,title:'Outside area'}];
    loadBook({name:'Screening',index:0,sheets:[s]});
  });
  const preview=p.getByRole('dialog',{name:'Print preview'});
  const open=async()=>{await press('Control+p');await preview.waitFor()};
  const close=async()=>{await press('Escape');await preview.waitFor({state:'detached'})};
  await open();
  const geometry=await run(()=>{
    const plan=printPreview.plan;
    return plan.pages.map((part,i)=>{
      const page=renderPaper(plan,i),svg=page.querySelector('.plot-svg');
      return [page.querySelectorAll('.plot-svg').length,svg.textContent.includes('Ticket sales'),
        ...['left','top','width','height'].map(k=>parseInt(svg.style[k])),
        ...['left','top','width','height'].map(k=>parseInt(svg.parentNode.style[k]))];
    });
  });
  assert.deepEqual(geometry,[
    [1,true,108,69,350,205,0,0,300,180],[1,true,108,-111,350,205,0,30,300,330],
    [1,true,-192,69,350,205,100,0,300,180],[1,true,-192,-111,350,205,100,30,300,330]
  ]);
  const n=()=>preview.locator('.plot-svg').count();
  const layout=preview.getByLabel('Chart placement',{exact:true}),enabled=preview.getByLabel('Include charts');
  await enabled.uncheck();assert.equal(await n(),0);
  await enabled.check();await layout.selectOption('below');
  assert.equal(await n(),0);
  const last=await run(()=>{
    const plan=printPreview.plan;
    return plan.pages.flatMap((part,i)=>[...renderPaper(plan,i).querySelectorAll('.plot-svg')].map(el=>el.textContent));
  });
  assert.equal(last.length,1);assert.match(last[0],/Ticket sales/);
  await layout.selectOption('sheet');assert.equal(await n(),1);
  await preview.getByLabel('Print area',{exact:true}).selectOption('selection');
  assert.equal(await n(),0);
  await close();
  const setPrint=async print=>{
    await run(()=>chartDialog(0));
    const dlg=p.locator('.chart-dialog');
    await dlg.getByLabel('Print with sheet').setChecked(print);
    await dlg.getByRole('button',{name:'Save chart'}).click();
    await dlg.waitFor({state:'detached'});
  };
  await setPrint(false);
  await open();assert.equal(await n(),0);await close();
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/PrintCharts.xlsx',bytes);
  const anchor=strFromU8(unzipSync(bytes)['xl/drawings/drawing1.xml']);
  assert.equal((anchor.match(/fPrintsWithSheet="0"/g)||[]).length,2);
  assert.equal((anchor.match(/name="Private funnel" hidden="1"/g)||[]).length,2);
  await openFile('ScreeningImport.xlsx',bytes);await p.waitForFunction(()=>book.name==='ScreeningImport');
  assert.deepEqual(await run(()=>current().plots.map(p=>[p.kind,p.print!==false])),[['column',false],['funnel',false],['column',true]]);
  assert.deepEqual(await run(()=>[current().plots[1].objectName,current().plots[1].hidden]),['Private funnel',true]);
  await open();assert.equal(await n(),0);await close();
  await setPrint(true);
  await open();assert.equal(await n(),1);await close();
  await run(()=>change(()=>{current().hidePlots=true}));
  await open();assert.equal(await n(),0);await close();
});
