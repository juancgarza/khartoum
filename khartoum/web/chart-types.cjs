'use strict';
const fs=require('node:fs'),path=require('node:path'),os=require('node:os');
const {execFileSync}=require('node:child_process'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Combination, stacked, bubble, radar and stock charts',async({run,p,assert,go,menu,exportFile,openFile})=>{
  await run(()=>{
    const sales=sheet('Lab',[['Month','Revenue','Cost','Margin','Target'],
      ['Jan','20500','13600','0.33','0.3'],['Feb','17450','10600','0.39','0.3'],
      ['Mar','23890','15200','0.36','0.32'],['Apr','26200','18800','0.28','0.32'],
      ['May','32450','21200','0.35','0.36'],['Jun','36300','20800','0.43','0.36']]);
    for(let i=2;i<=7;i++)for(const x of ['D','E'])sales.styles[x+i]={format:'percent'};
    loadBook({name:'Summer',index:0,sheets:[sales]});
  });
  await go('A1:E7');await menu('Insert','Chart…');
  const dlg=p.locator('.chart-dialog'),get=label=>dlg.getByLabel(label,{exact:true});
  await get('Chart type').selectOption('combo');
  await get('Chart title').fill('Margin recovered in June');
  await get('Series 3 chart type').selectOption('line');
  await get('Series 3 secondary axis').check();
  await get('Vertical axis title').fill('Sales ($)');
  await get('Secondary axis title').fill('Rate');
  await get('Series 3 color').fill('#10675c');
  assert.equal(await dlg.locator('.plot-preview polyline').count(),2);
  assert.ok(await dlg.locator('.plot-preview .secondary-axis').count()>2);
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-combo.png'});
  await p.setViewportSize({width:390,height:844});
  assert.ok(await dlg.evaluate(el=>el.scrollWidth<=el.clientWidth+1));
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-combo-phone.png'});
  await p.setViewportSize({width:1320,height:884});await dlg.locator('button.primary').click();
  assert.equal(await p.locator('.custom-chart .axis-title').count(),2);
  assert.match(await p.locator('.custom-chart .secondary-axis').last().textContent(),/%/);
  const types=await run(()=>{
    const s=sheet('Types',[['X','Open','High','Low','Close'],
      ['1','22','26','18','20'],['3','20','28','17','24'],['5','24','29','22','27'],['6','27','31','26','30']]);
    s.plots=extraPlotKinds.filter(([kind])=>kind!=='combo').map(([kind],j)=>({
      ...defaultPlot,kind,title:kind,l:0,t:0,r:kind==='stock'?4:2,d:4,
      x:j%2*4,y:6+Math.floor(j/2)*13,width:455,height:248,labels:true,palette:'Marine'
    }));
    s.plots.push({...s.plots.at(-1),title:'High Low Close',l:1,x:4});
    add(s);
    const check=()=>{
      const plots=current().plots;
      return plots.map(plot=>{
        const data=plotData(current(),plot),svg=plotSVG(plot,data);
        if(/NaN|Infinity/.test(svg.outerHTML))throw Error('Nonfinite geometry '+plot.kind);
        return {kind:plot.kind,categories:data.categories,series:data.series.map(g=>[g.name,g.data,g.sizes]),palette:plot.palette};
      });
    };
    return check();
  });
  const combo=()=>run(()=>{
    const s=book.sheets[0],p=s.plots[0];
    return [p.kind,p.combo,p.yTitle,p.secondaryTitle,plotData(s,p).series.map(s=>s.color)];
  });
  const settings=await combo();
  assert.deepEqual(settings.slice(0,4),['combo',[{kind:'column',secondary:false},{kind:'column',secondary:false},
    {kind:'line',secondary:true},{kind:'line',secondary:true}],'Sales ($)','Rate']);
  assert.equal(settings[4][2],'#10675c');
  const check=async()=>{
    assert.deepEqual(await combo(),settings);
    assert.deepEqual(await run(()=>current().plots.map(plot=>{
      const data=plotData(current(),plot);
      return {kind:plot.kind,categories:data.categories,series:data.series.map(g=>[g.name,g.data,g.sizes]),palette:plot.palette};
    })),types);
    const geom=await run(()=>{
      const chart=kind=>{
        const p=current().plots.find(p=>p.kind===kind);
        return plotSVG(p,plotData(current(),p));
      };
      return [chart('stock').querySelectorAll('.stock-mark').length,
        chart('bubble').querySelectorAll('circle').length,chart('radar').querySelectorAll('polygon').length,
        chart('percentArea').querySelectorAll('polygon').length,chart('percentColumn').textContent.includes('100%')];
    });
    assert.ok(geom[2]>2);assert.deepEqual([geom[0],geom[1],geom[3],geom[4]],[4,4,2,true]);
  };
  await check();
  const file=await exportFile('Excel workbook (.xlsx)');
  if(process.env.CHART_TYPES)fs.writeFileSync(process.env.CHART_TYPES,file);
  const parts=unzipSync(file),xml=strFromU8(parts['xl/charts/chart1.xml']);
  assert.match(xml,/<c:barChart>/);assert.match(xml,/<c:lineChart>/);
  assert.match(xml,/<c:axPos val="r"/);assert.match(xml,/<c:axId val="202"/);
  await openFile('Typed.xlsx',file);
  await p.waitForFunction(()=>book.name==='Typed');
  assert.deepEqual(await run(()=>book.importWarnings||[]),[]);
  await check();
  if(process.env.OPENPYXL){
    const dir=fs.mkdtempSync(path.join(os.tmpdir(),'kh-extra-'));
    try{
      const path1=path.join(dir,'Types.xlsx');fs.writeFileSync(path1,file);
      execFileSync(process.env.PYTHON||'python3',[path.join(__dirname,'chart_fixture.py'),'types',path1],{stdio:'inherit'});
      await openFile('Foreign.xlsx',fs.readFileSync(path1));await p.waitForFunction(()=>book.name==='Foreign');
      assert.deepEqual(await run(()=>book.importWarnings||[]),[]);
      assert.deepEqual(await run(()=>current().plots.map(p=>p.kind)),['combo','percentArea','bubble','filledRadar']);
      assert.equal(await run(()=>current().plots[0].combo[1].secondary),true);
      assert.deepEqual(await run(()=>plotData(current(),current().plots[2]).series[0].sizes),[1,4,6,8]);
    }finally{fs.rmSync(dir,{recursive:true,force:true})}
  }
});
