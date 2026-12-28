'use strict';
const fs=require('node:fs');
const {unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Blood trendlines, fitted equations and native Excel error bars',async({run,p,go,menu,assert,exportFile,openFile})=>{
  const close=(x,y)=>assert.ok(Number.isFinite(x)&&Math.abs(x-y)<1e-7*Math.max(1,Math.abs(y)),x+' != '+y);
  const fits=await run(()=>{
    const x=[1,2,3,4,5],samples=[
      [{trend:'linear',forward:2,backward:1},[4,6,8,10,12]],
      [{trend:'poly',order:2},[4,9,16,25,36],x.map(v=>v+45000)],
      [{trend:'linear',intercept:0},[3,6,9,12,15]],
      [{trend:'movingAvg',period:2},[3,6,9,12,15]],
      [{trend:'exp'},[1,2,4,8,16]],
      [{trend:'log'},x.map(v=>Math.log(v)+1)],
      [{trend:'power'},[1,4,9,16,25]],
      [{trend:'linear'},[3,null,9,12,15]],
      [{trend:'log'},[4,5,6,7,8],[0,1,2,3,4]]
    ];
    return samples.map(([config,y,xs])=>{
      const r=trendFit({...config,errors:'stdErr'},xs||x,y);
      return [r.points?.[0]?.[1],r.points?.at(-1)?.[1],r.rsq,r.deviation];
    });
  });
  for(const [j,[first,last]] of [[2,16],[4,36],[3,15],[4.5,13.5],[1,16],[1,Math.log(5)+1],[1,25],[3,15]].entries()){
    close(fits[j][0],first);close(fits[j][1],last);
    if(j!==3)close(fits[j][2],1);
  }
  close(fits[0][3],Math.SQRT2);assert.equal(fits[8][0],undefined);
  await run(()=>{
    const s=sheet('Sales',[['Units','Return','Upper','Lower'],['1','4','2','1'],['2','6','3','2'],
      ['3','8','2','1'],['4','10','2','2'],['5','12','2','1']]);
    loadBook({name:'Models',index:0,sheets:[s]});
  });
  await go('A1:B6');await menu('Insert','Chart…');
  const dlg=p.locator('.chart-dialog'),get=label=>dlg.getByLabel(label,{exact:true});
  await get('Chart type').selectOption('scatter');
  await get('Chart title').fill('Return per unit');
  await dlg.getByText('Trendlines and error bars').click();
  await get('Trendline').selectOption('linear');
  await get('Forward').fill('2');
  await get('Show equation').check();await get('Show R²').check();
  await get('Error bars').selectOption('cust');
  await get('Positive errors').fill('C2:C6');await get('Negative errors').fill('D2:D6');
  assert.equal(await dlg.locator('.problem').innerText(),'');
  assert.equal(await dlg.locator('.plot-error').count(),5);
  assert.match(await dlg.locator('.fit-caption').textContent(),/y = 2x \+ 2.*R² = 1/);
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-trend.png'});
  await dlg.locator('button.primary').click();
  const stats=()=>run(()=>{
    const p=current().plots[0],a=plotData(current(),p).series[0].analysis;
    return [a.points.at(-1),a.errors[0],a.caption];
  });
  const first=await stats();assert.deepEqual(first.slice(0,2),[[7,16],[3,6]]);
  await run(()=>writeCells(()=>set(1,5,'15')));
  assert.notDeepEqual(await stats(),first);
  await p.click('#undo');assert.deepEqual(await stats(),first);
  await run(()=>{
    const s=current(),input=s.plots[0];
    const plans=[['movingAvg','stdErr'],['poly','percentage'],['log','stdDev'],['exp','fixedVal'],['power','']];
    change(()=>{
      for(const [j,[trend,errors]] of plans.entries()){
        const o={trend,errors};
        if(trend==='movingAvg')o.period=2;
        else{o.forward=0;o.backward=0;o.r2=true;o.equation=true}
        if(trend==='poly')o.order=2;
        if(errors){o.direction='both';o.caps=true;if(errors!=='stdErr')o.amount=1}
        s.plots.push({...input,kind:['line','column','bar','area','scatter'][j],analysis:[o],y:20+15*j});
      }
    },true);
  });
  const file=await exportFile('Excel workbook (.xlsx)');
  if(process.env.CHART_STATS)fs.writeFileSync(process.env.CHART_STATS,file);
  const parts=unzipSync(file),xml=strFromU8(parts['xl/charts/chart1.xml']);
  assert.match(xml,/<c:trendlineType val="linear"/);
  assert.match(xml,/<c:errValType val="cust"/);
  assert.match(xml,/'Sales'!\$D\$2:\$D\$6/);
  await openFile('Roundtrip.xlsx',file);await p.waitForFunction(()=>book.name==='Roundtrip');
  assert.deepEqual(await run(()=>book.importWarnings||[]),[]);
  assert.deepEqual(await stats(),first);
  assert.deepEqual(await run(()=>current().plots.map(p=>p.analysis[0].trend)),['linear','movingAvg','poly','log','exp','power']);
  await run(()=>writeCells(()=>set(2,1,'12')));
  assert.deepEqual((await stats())[1],[3,16]);
});
