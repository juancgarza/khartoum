'use strict';
const fs=require('node:fs'),path=require('node:path'),{unzipSync,strFromU8}=require('fflate');
const {execFileSync}=require('node:child_process');
require('./harness.cjs')('3-D chart camera, depth axes, surface bands and contour interpolation',
async({p,run,assert,go,menu,press,exportFile,openFile})=>{
  await run(()=>{
    const grid=[['Lap','North','West','South','East'],
      ['Jan','2','5','8','4'],['Feb','6','12','19','5'],['Mar','17','40','29','12'],
      ['Apr','12','35','20','23'],['May','2','5','8','12'],['Jun','10','7','3','8']];
    loadBook({name:'Scenes',index:0,sheets:[sheet('Observations',grid)]});
  });
  const dlg=p.locator('.chart-dialog'),get=name=>dlg.getByLabel(name,{exact:true});
  await go('A1:E7');await menu('Insert','Chart…');
  await get('Chart type').selectOption('column3D');
  await dlg.getByText('3-D rotation and scale').click();
  await get('Chart title').fill('Entries by region');await get('Color palette').selectOption('Marine');
  const geometry=()=>dlg.locator('.chart-prism path').first().getAttribute('d');
  const original=await geometry();
  await get('Tilt').fill('29');await get('Rotation').fill('364');
  assert.match(await dlg.locator('.problem').textContent(),/360/);
  await get('Rotation').fill('38');
  await get('Right angle axes').uncheck();
  await get('Perspective').fill('22.5');
  await get('Depth').fill('135');await get('Height').fill('112');
  assert.equal(await dlg.locator('.problem').textContent(),'');
  assert.notEqual(await geometry(),original);
  if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-depth-dialog.png'});
  await dlg.locator('button.primary').click();
  await run(()=>{
    const s=current();
    for(const [j,[kind,title]] of depthKinds.entries()){
      if(!j)continue;
      s.plots.push({...defaultPlot,kind,title,x:j%2*6,y:9+13*Math.floor(j/2),l:0,t:0,r:kind==='pie3D'?1:4,d:6,
        width:490,height:248,palette:'Marine',view:chartView({kind})});
    }
  });
  const state=()=>run(()=>{
    const s=current();
    return s.plots.map(p=>{
      validatePlot(p);
      const data=plotData(s,p),svg=plotSVG(p,data);
      if(/NaN|Infinity|undefined/.test(svg.outerHTML))throw Error('Nonfinite geometry in '+p.kind);
      const count=svg.querySelectorAll('.chart-prism,.chart-ribbon,.chart-area3d,.chart-slice,.surface-cell').length;
      const layers=svg.querySelectorAll('.color-band,.isoline,.surface-grid').length;
      return [p.kind,count,layers,p.view,data.series.map(s=>[s.range,s.name,s.data]),p.title,p.palette];
    });
  });
  const before=await state();
  assert.deepEqual(before.map(x=>x[1]),[24,24,24,24,24,24,24,20,20,20,20,6,15,15,15,15]);
  assert.ok(before.slice(-4).every(r=>r[2]>=15));
  assert.deepEqual(before[0][3],{tilt:29,turn:38,depth:135,height:112,parallel:false,perspective:45});
  const lines=await run(()=>surfaceIsoline([[0,0,0],[1,2,0],[1,0,1]],1));
  assert.deepEqual(lines,[[.5,1,0],[1,1,.5]]);
  if(process.env.SHOTS){
    await p.setViewportSize({width:1366,height:993});
    for(let sheet=0;sheet<2;sheet++){
      await run(row=>{
        const host=element('div');host.id='views';
        host.style.cssText='position:fixed;inset:0;display:grid;grid-template-columns:repeat(3,440px);gap:11px;padding:12px;background:#272428;z-index:99999;align-content:start';
        for(const plot of current().plots.slice(row*8,row*8+8))host.append(plotSVG(plot,plotData(current(),plot),440,288));
        document.body.append(host);
      },sheet);
      await p.screenshot({path:'/tmp/kh-depth-'+sheet+'.png'});await run(()=>document.querySelector('#views').remove());
    }
    await p.setViewportSize({width:1320,height:884});
  }
  const bytes=await exportFile('Excel workbook (.xlsx)'),xml=unzipSync(bytes);
  const getXML=i=>strFromU8(xml['xl/charts/chart'+i+'.xml']);
  assert.match(getXML(1),/<c:bar3DChart>.*<c:grouping val="standard"/);
  assert.match(getXML(1),/<c:serAx>/);assert.doesNotMatch(getXML(2),/<c:serAx>/);
  assert.match(getXML(8),/<c:line3DChart>/);assert.match(getXML(9),/<c:area3DChart>/);
  assert.match(getXML(12),/<c:pie3DChart>/);assert.match(getXML(13),/<c:surface3DChart>/);
  assert.match(getXML(16),/<c:surfaceChart><c:wireframe val="1"/);
  if(process.env.AUDIT_OUT)fs.writeFileSync(path.join(process.env.AUDIT_OUT,'Depth.xlsx'),bytes);
  await openFile('Depth.xlsx',bytes);await p.waitForFunction(()=>book.name==='Depth');
  assert.deepEqual(await run(()=>book.importWarnings||[]),[]);
  assert.deepEqual(await state(),before);
  await run(()=>{writeCells(()=>set(2,3,'-50'))});
  const after=await state();
  assert.equal(after[12][4][1][2][2],-50);
  assert.notDeepEqual(after[14],before[14]);
  await press('Control+z');assert.deepEqual(await state(),before);
  if(process.env.OPENPYXL)execFileSync(process.env.PYTHON||'python3',['-c',[
    'import sys,io,openpyxl,zipfile',
    'from openpyxl.chart.chartspace import ChartSpace',
    'from openpyxl.xml.functions import fromstring',
    'source=sys.stdin.buffer.read()',
    'charts=openpyxl.load_workbook(io.BytesIO(source)).active._charts',
    'assert len(charts)==16 and charts[0].z_axis.axId==103',
    // openpyxl.reader copies walls but omits view3D from the high-level chart.
    'root=fromstring(zipfile.ZipFile(io.BytesIO(source)).read("xl/charts/chart1.xml"))',
    'view=ChartSpace.from_tree(root).chart.view3D',
    'assert view.rotY==38 and view.perspective==45 and view.depthPercent==135',
    'assert charts[-1].wireframe and not charts[-2].wireframe',
    'assert charts[-4].series[1].val.numRef.f.endswith("!$C$2:$C$7")',
  ].join('\n')],{input:bytes});
});
