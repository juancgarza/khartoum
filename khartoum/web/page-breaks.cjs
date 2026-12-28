'use strict';
const fs=require('node:fs'),{spawnSync,execFileSync}=require('node:child_process');
const {unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Page break preview, drag, print areas, zoom, PDF and Excel',async({p,run,press,go,click,menu,assert,exportFile,openFile})=>{
  await p.waitForFunction(()=>window.khartoumReady);
  const layer=p.locator('#pageBreakLayer'),toolbar=p.locator('#breakTools');
  const shot=async name=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-break-'+name+'.png'})};
  const tool=name=>toolbar.getByRole('button',{name,exact:true}).click();
  const act=async (which,item)=>{await tool(which);await p.locator('#menu').getByRole('button',{name:item,exact:true}).click()};
  const line=(axis,id,area=0)=>layer.locator('[data-area="'+area+'"][data-axis="'+axis+'"][data-index="'+id+'"]');
  const count=()=>run(()=>pageLayerState.plan.pages.length);
  const settings=()=>run(()=>{const s=current(),page=s.page||{};return [s.zoom||100,s.pageBreakPreview||false,page.colBreaks||[],page.rowBreaks||[],page.areas||[]]});
  const center=async locator=>{const r=await locator.boundingBox();return [r.x+r.width/2,r.y+r.height/2]};
  async function drag(axis,id,to,other=0,cancel=false){
    const row=axis==='y',pos=await center(line(axis,id,other));
    const target=await run(([axis,to])=>{
      const g=gridState,r=view.getBoundingClientRect();
      return (axis==='x'?r.left:r.top)+breakPixel(g[axis],to)*g.scale;
    },[axis,to]);
    await p.mouse.move(...pos);await p.mouse.down();pos[+row]=target;
    await p.mouse.move(...pos,{steps:8});
    await p.waitForFunction(()=>breakDrag?.ghost.hidden===false);
    if(cancel){await shot('drag');await press('Escape')}
    await p.mouse.up();
  }
  const sample=()=>run(()=>{
    const labels=['Show','Balcony','Stalls','Boxes','Guests','Returned','Staff','Gross','Refunds','Fees','Net'];
    const data=seq(54).map(i=>['Show '+String(i+1).padStart(2,'0'),''+(42+i%16),''+(56+i%5),''+(11+i%4),''+(i%12),''+(i%3),''+(11+i%3),
      '=B'+(i+2)+'*35+C'+(i+2)+'*65+D'+(i+2)+'*110','=F'+(i+2)+'*35','=ROUND(H'+(i+2)+'*0.035,0)','=H'+(i+2)+'-I'+(i+2)+'-J'+(i+2)]);
    const s=sheet('Evening shows',[labels,...data]);
    s.freezeRows=1;s.freezeCols=1;s.zoom=120;
    s.widths=Object.fromEntries(labels.map((_,i)=>[i,i?110:130]));
    s.heights=Object.fromEntries(seq(data.length+1).map(i=>[i,30]));
    for(let x=0;x<labels.length;x++)s.styles[ref(x,0)]={bold:true,bg:'#702439',color:'#ffffff'};
    for(let y=1;y<=data.length;y++)for(let x=7;x<labels.length;x++)
      s.styles[ref(x,y)]={numFmt:'$#,##0',...(x===10?{bold:true,bg:'#39222b',color:'#ffbec5'}:{})};
    s.print={paper:'Letter',orientation:'portrait',fit:'actual',repeat:true,titles:true};
    s.page={rows:[0,0],columns:[0,0],order:'overThenDown'};
    loadBook({name:'Box office',index:0,sheets:[s,sheet('Totals',[['=SUM(\'Evening shows\'!K2:K55)']])]});
  });
  await sample();await menu('View','Page break preview');
  assert.deepEqual(await settings(),[60,true,[],[],[]]);assert.equal(await count(),4);
  assert.equal(await layer.locator('.automatic').count(),2);assert.equal(await layer.locator('.outer').count(),3);
  const [x,y]=await run(()=>['x','y'].map(axis=>pageLayerState.lines.find(l=>l.axis===axis&&!l.edge).id));
  assert.equal(x,6);assert(y>=27&&y<=30);
  await shot('start');
  await drag('x',x,4,0,true);
  assert.deepEqual(await settings(),[60,true,[],[],[]]);assert.equal(await layer.locator('.break-ghost').count(),0);
  await drag('x',x,4);
  assert.deepEqual(await settings(),[60,true,[4],[],[]]);
  await drag('y',y,18);assert.deepEqual(await settings(),[60,true,[4],[18],[]]);
  assert.equal(await layer.locator('.manual').count(),2);
  await shot('manual');
  await line('y',18).click();const dialog=p.getByRole('dialog',{name:'Move page break'});
  await dialog.getByLabel('Break before row').fill('21');await dialog.locator('.primary').click();
  assert.deepEqual(await settings(),[60,true,[4],[20],[]]);
  await line('x',4).focus();await press('ArrowRight');
  assert.deepEqual(await settings(),[60,true,[5],[20],[]]);
  await press('Control+z');assert.deepEqual(await settings(),[60,true,[4],[20],[]]);
  await act('Breaks','Reset all page breaks');assert.equal(await count(),4);
  // Pull an automatic boundary beyond its former limit. The print scale
  // must change as well or the old automatic break would still be present.
  await drag('x',x,7);
  assert((await run(()=>current().page.scale))<100);
  assert.deepEqual(await run(()=>pageLayerState.lines.filter(l=>l.axis==='x'&&!l.edge).map(l=>l.id)),[7]);
  await press('Control+z');assert.equal(await count(),4);
  await go('E18');await act('Breaks','Insert page break');assert.deepEqual(await settings(),[60,true,[4],[17],[]]);
  await act('Breaks','Remove page break');assert.deepEqual(await settings(),[60,true,[],[],[]]);
  await drag('x',11,8);
  assert.deepEqual((await settings())[4],[[0,0,7,54]]);
  await go('A1:F17');await act('Print area','Set print area');
  await go('A18:F30');await act('Print area','Add to print area');
  assert.deepEqual((await settings())[4],[[0,0,5,29]]);
  await go('H1:K17');await act('Print area','Add to print area');
  assert.deepEqual((await settings())[4],[[0,0,5,29],[7,0,10,16]]);
  await go('B12');await act('Breaks','Break before row 12');
  assert.deepEqual((await settings())[3],[11]);
  const planned=await count();
  assert.equal(planned,4);await shot('areas');
  await toolbar.getByLabel('Go to printed page').selectOption('2');
  assert.equal(await p.inputValue('#address'),'H1');
  await tool('Print / PDF');assert.equal(await p.locator('dialog .page-counter').innerText(),'3 / 4');await press('Escape');
  const pdf=await p.pdf({preferCSSPageSize:true,printBackground:true});
  await p.waitForFunction(()=>!document.querySelector('#printout'));
  if(spawnSync('pdftotext',['-v']).status===0){
    const pages=execFileSync('pdftotext',['-layout','-','-'],{input:pdf}).toString().split('\f').filter(Boolean);
    if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Breaks.pdf',pdf);
    assert.equal(pages.length,planned);
    assert.match(pages[0],/Show 10/);assert.doesNotMatch(pages[0],/Show 11/);assert.match(pages[1],/Show 11/);
    assert.match(pages[2],/Gross/);assert.match(pages[3],/Gross/);
    assert(!pages.join('').includes('Drag to adjust'));
  }
  await run(()=>scale(70));await tool('Normal view');
  assert.equal(await p.isVisible('#pageBreakLayer'),false);assert.deepEqual((await settings()).slice(0,2),[120,false]);
  await p.click('#pageMode');
  assert.deepEqual((await settings()).slice(0,2),[70,true]);
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Breaks.xlsx',bytes);
  const xml=strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  for(const text of ['view="pageBreakPreview"','zoomScale="70"','zoomScaleSheetLayoutView="70"','zoomScaleNormal="120"','<rowBreaks','id="11"'])assert(xml.includes(text));
  await openFile('Splits.xlsx',bytes);await p.waitForFunction(()=>book.name==='Splits');
  assert.deepEqual(await settings(),[70,true,[],[11],[[0,0,5,29],[7,0,10,16]]]);
  assert.equal(await count(),planned);
  await p.locator('#tabs [data-sheet="1"]').click();assert(await toolbar.isHidden());
  await p.locator('#tabs [data-sheet="0"]').click();assert(await toolbar.isVisible());
  await act('Breaks','Reset all page breaks');
  await go('A:C');await act('Print area','Set print area');
  assert.deepEqual(await run(()=>pageLayerState.areas[0].area),[0,0,2,54]);
  await go('1:6');await act('Print area','Set print area');
  assert.deepEqual(await run(()=>pageLayerState.areas[0].area),[0,0,10,5]);
  await act('Print area','Clear print area');
  await run(()=>change(()=>{current().page.areas=[[0,0,16382,1048574]]},true));
  assert.match(await toolbar.getByRole('alert').innerText(),/250,000/);
  assert.equal(await layer.locator('.break-line').count(),0);
  await act('Print area','Clear print area');
  await go('B45');await p.keyboard.type('126');await press('Enter');
  assert.equal(await run(()=>valueAt(1,44)),'126');await shot('scroll');
  await p.setViewportSize({width:390,height:804});await shot('phone');
  assert(await toolbar.isVisible());
  for(const width of [390,360,320]){
    await p.setViewportSize({width,height:804});
    assert(await toolbar.evaluate(el=>{const b=el.querySelector('.break-normal').getBoundingClientRect();return b.right<=innerWidth&&b.left>0}));
  }
  await p.setViewportSize({width:390,height:804});
  await menu('View');await p.locator('#menu').getByRole('button',{name:'Normal view',exact:true}).click();assert.equal(await run(()=>zoom),120);
  await p.setViewportSize({width:1320,height:884});
  await run(()=>{document.documentElement.dataset.theme='paper';toggleBreakPreview()});
  await go('A1');await shot('paper');
  const implicitZoom=await run(()=>{
    const path='xl/worksheets/sheet1.xml',files=unpackWorkbook(excelBytes()),xml=xmlPart(files,path);
    const v=firstTag(xml,'sheetView');
    v.removeAttribute('zoomScale');v.removeAttribute('zoomScaleSheetLayoutView');
    savePart(files,path,xml);
    loadBook(fromExcel(Codec.zipSync(files),'No explicit zoom'));
    const result=[zoom,!!current().pageBreakPreview];
    loadBook(fromExcel(excelBytes(),'Reopened'));
    return result.concat(zoom,!!current().pageBreakPreview);
  });
  assert.deepEqual(implicitZoom,[100,true,100,true]);
});
