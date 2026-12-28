'use strict';
const fs=require('node:fs'),{execFileSync}=require('node:child_process');
const {strFromU8,unzipSync}=require('fflate');
require('./harness.cjs')('Pictures in cells, IMAGE, drawing anchors and Excel rich data',async({p,run,go,press,click,menu,assert,exportFile,openFile})=>{
  const png=async color=>Buffer.from(await run(color=>{
    const canvas=document.createElement('canvas');
    canvas.width=144;canvas.height=88;
    const c=canvas.getContext('2d');
    c.fillStyle='#f3ede1';c.fillRect(0,0,144,88);
    c.fillStyle=color;c.beginPath();c.roundRect(22,14,100,60,15);c.fill();
    c.strokeStyle='#f5c66e';c.lineWidth=4;c.strokeRect(57,29,30,30);
    return canvas.toDataURL().split(',')[1];
  },color),'base64');
  const red=await png('#a21139'),navy=await png('#1f3d64');
  const upload=buffer=>({name:'Saddle cloth.png',mimeType:'image/png',buffer});
  const form=p.locator('dialog[open]').last(),field=name=>form.getByLabel(name,{exact:true});
  const shot=async name=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-picture-'+name+'.png'})};
  const source='https://media.invalid/saddle.png',requests=[];
  await p.route('https://media.invalid/**',async route=>{
    const req=route.request();
    requests.push({url:req.url(),ref:req.headers()['referer'],cookie:req.headers()['cookie']});
    if(req.url()===source)return route.fulfill({status:200,body:red,contentType:'image/png',headers:{'access-control-allow-origin':'*'}});
    return route.fulfill({status:302,headers:{'access-control-allow-origin':'*',location:source}});
  });
  await run(source=>{
    const s=sheet('Gear',[
      ['Product','Picture','Cost','Selection','Web copy','Size'],
      ['Red','','82','=XLOOKUP("Navy",A2:A3,B2:B3)','=IMAGE(A5,"Parcel",3,50)','=TYPE(B2)'],
      ['Navy','','64','=XLOOKUP(D2,B2:B3,C2:C3)','=IMAGE(A5,"Stretched",1)','=ISFORMULA(B2)'],[],
      [source],['=SEQUENCE(2,2)']
    ]);
    s.widths={0:142,1:145,2:105,3:172,4:151,5:112};
    s.heights={1:90,2:90};
    s.plots=[{...defaultPlot,l:0,t:0,r:2,d:2,fields:[0,2],kind:'column',x:5,y:6,width:342,height:245,title:'Gear'}];
    s.print={fit:'page'};
    loadBook({name:'Pictures',sheets:[s],index:0});
  },source);
  assert.deepEqual(await run(()=>[valueAt(4,1),valueAt(4,2),model.imageRequests.length]),['#BLOCKED!','#BLOCKED!',1]);
  assert.deepEqual(requests,[]);
  const save=async()=>{
    await form.locator('.primary').click();
    assert.equal(await form.count(),0,await form.count()?await form.locator('.problem').textContent():'');
  };
  const place=async(addr,bytes,alt,over=false)=>{
    await go(addr);await menu('Insert','Picture…');
    await field('Picture file').setInputFiles(upload(bytes));await form.locator('.picture-preview img').waitFor();
    await field('Alt text').fill(alt);
    if(over)await field('Placement').selectOption('over');
    await shot(over?'over':'in');await save();
  };
  const img=addr=>p.locator('#cell-'+addr+' .cell-picture');
  await place('B2',red,'Garnet');await place('B3',navy,'Navy');
  assert.equal(await img('B2').getAttribute('alt'),'Garnet');
  assert.equal(await img('D2').getAttribute('alt'),'Navy');
  assert.deepEqual(await run(()=>[valueAt(3,2),valueAt(5,1),valueAt(5,2)]),['64','128','FALSE']);
  await run(()=>sortRecords([0,1,2,2],[{x:2,order:1}]));
  assert.equal(await img('B2').getAttribute('alt'),'Navy');
  assert.equal(await run(()=>valueAt(3,2)),'64');await press('Control+z');
  await run(()=>{select(3,1);const clip=captureRange();select(3,3);pasteCells('values',clip)});
  assert.equal(await img('D4').getAttribute('alt'),'Navy');
  await run(()=>{select(3,3);const clip=captureRange(true);select(1,3);pasteCells('all',clip)});
  assert.equal(await img('D4').count(),0);assert.equal(await img('B4').count(),1);
  await go('B4');await press('Delete');assert.equal(await img('B4').count(),0);await press('Control+z');
  assert.equal(await img('B4').getAttribute('alt'),'Navy');
  await go('B4');await menu('Insert','Edit picture…');await field('Placement').selectOption('over');
  await field('Anchor cell').fill('B10');await save();
  const frame=p.locator('[data-drawing="0"]');await frame.waitFor();
  assert.equal(await img('B4').count(),0);
  await frame.focus();await press('ArrowRight');
  assert.deepEqual(await run(()=>[current().drawings[0].x,current().drawings[0].y]),[2,9]);
  await frame.focus();await press('Enter');
  await field('Placement').selectOption('cell');await field('Anchor cell').fill('B4');await save();
  assert.equal(await frame.count(),0);
  assert.equal(await img('B4').getAttribute('alt'),'Navy');
  await place('B10',red,'Halter & lead',true);await frame.waitFor();
  await frame.focus();await press('Enter');
  await form.locator('.drawing-link summary').click();
  await field('Object hyperlink').fill('https://example.org/equipment');
  await field('Link tooltip').fill('Catalogue');await save();
  const grip=await frame.locator('.chart-resize').boundingBox();
  await p.mouse.move(grip.x+6,grip.y+7);await p.mouse.down();
  await p.mouse.move(grip.x+71,grip.y+30,{steps:6});await p.mouse.up();
  const width=await run(()=>current().drawings[0].width);
  assert(width>144,'resized picture');
  const anchor=await frame.boundingBox();await p.mouse.move(anchor.x+15,anchor.y+34);await p.mouse.down();
  await p.mouse.move(anchor.x+34,anchor.y+72,{steps:6});await p.mouse.up();
  const drawing=await run(()=>current().drawings[0]);assert.equal(drawing.y,10);assert.equal(drawing.dx,19);
  assert.deepEqual(requests,[]);
  await menu('Data','Workbook pictures…');await shot('sources');await click('Load picture');
  await form.getByText('Saved offline',{exact:true}).waitFor();await press('Escape');
  assert.deepEqual(requests,[{url:source,ref:undefined,cookie:undefined}]);
  assert.equal(await img('E2').getAttribute('alt'),'Parcel');
  assert.equal(await img('E2').evaluate(i=>i.style.height),'50px');
  assert.equal(await img('E3').getAttribute('data-mode'),'1');
  await run(()=>{select(5,0);$('toast').hidden=true});await shot('sheet');
  const expected=()=>run(()=>[valueAt(3,2),valueAt(5,1),valueAt(5,2),valueAt(1,6),
    current().plots.length,book.media.length,current().drawings[0],
    renderPaper(printPlan('sheet',printPreferences(current())),0).querySelectorAll('img').length]);
  const base=await expected();assert.deepEqual(base,['64','128','FALSE','4',1,2,drawing,7]);
  await run(()=>writeCells(()=>set(2,6,'=FILTER({1;2},{0;0})')));
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.IMAGE_FIXTURE)fs.writeFileSync(process.env.IMAGE_FIXTURE,bytes);
  const files=unzipSync(bytes),xml=path=>strFromU8(files['xl/'+path+'.xml']);
  assert.equal(Object.keys(files).filter(f=>f.startsWith('xl/media/')).length,2);
  assert.match(xml('richData/rdrichvaluestructure'),/_localImage/);assert.match(xml('richData/rdrichvaluestructure'),/_webimage/);
  assert.match(xml('richData/rdrichvaluestructure'),/_error/);
  assert.match(xml('metadata'),/XLDAPR/);assert.match(xml('metadata'),/XLRICHVALUE/);
  assert.match(xml('worksheets/sheet1'),/_xlfn\.IMAGE/);
  assert.match(xml('drawings/drawing1'),/xdr:pic/);assert.match(xml('drawings/drawing1'),/c:chart/);
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Picture-Links.xlsx',bytes);
  await openFile('Gear again.xlsx',bytes);await p.waitForFunction(()=>book.name==='Gear again');
  assert.deepEqual(await run(()=>current().drawings[0].hyperlink),{type:'External',target:'https://example.org/equipment',tooltip:'Catalogue'});
  assert.deepEqual(await run(()=>book.importWarnings||[]),[]);
  assert.deepEqual(await expected(),base.with(6,{...drawing,objectName:'Picture 2'}));assert.equal(requests.length,1);
  await run(()=>{select(0,0);shiftGrid('row',false,2)});
  assert.equal(await img('B4').getAttribute('alt'),'Garnet');assert.equal(await run(()=>current().drawings[0].y),12);
  await press('Control+z');
  const frozen=await exportFile('Excel values only (.xlsx)');
  assert(!unzipSync(frozen)['xl/richData/rdRichValueWebImage.xml']);
  await openFile('Frozen.xlsx',frozen);await p.waitForFunction(()=>book.name==='Frozen');
  assert.equal(await img('E2').getAttribute('alt'),'Parcel');assert.equal(await img('D2').getAttribute('alt'),'Navy');
  assert.equal(await run(()=>valueAt(2,6)),'#CALC!');
  assert.equal(await run(()=>book.imageSources?.length||0),0);
  await run(()=>writeCells(()=>set(4,2,'=IMAGE("https://media.invalid/redirect")')));
  await menu('Data','Workbook pictures…');await click('Load picture');await form.getByText('Unavailable',{exact:true}).waitFor();
  assert.equal(requests.length,2);assert.equal(await run(()=>valueAt(4,2)),'#CONNECT!');
  await form.locator('input[type=file]').setInputFiles(upload(navy));
  await form.getByText('Saved offline',{exact:true}).waitFor();await press('Escape');
  assert.equal(await img('E3').count(),1);assert.equal(requests.length,2);
  await assert.rejects(run(()=>newPictureAsset(new TextEncoder().encode('<svg onload="alert(1)"/>'))),/PNG/);
  await assert.rejects(run(()=>pictureSource('https://user@media.invalid/a')),/credentials/);
  if(process.env.XLSXWRITER){
    const data=execFileSync('python3',['-c',[
      'import io,sys,xlsxwriter','png=sys.stdin.buffer.read()','out=io.BytesIO()','w=xlsxwriter.Workbook(out)','s=w.add_worksheet()',
      's.embed_image("B2","blue.png",{"image_data":io.BytesIO(png),"description":"Navy"})',
      's.insert_image("C7","blue.png",{"image_data":io.BytesIO(png),"description":"Logo","x_offset":13})',
      's.write_dynamic_array_formula("D1:D3","=SEQUENCE(3)")','w.close()','sys.stdout.buffer.write(out.getvalue())'
    ].join('\n')],{input:navy});
    await openFile('Independent.xlsx',data);await p.waitForFunction(()=>book.name==='Independent');
    assert.equal(await img('B2').getAttribute('alt'),'Navy');
    assert.deepEqual(await run(()=>[valueAt(3,2),current().drawings[0].alt,current().drawings[0].dx,book.media.length]),['3','Logo',13,1]);
  }
  await p.setViewportSize({width:390,height:844});await go('B2');await menu('Insert','Edit picture…');
  await shot('phone');assert(await form.evaluate(el=>el.scrollWidth<=el.clientWidth&&el.getBoundingClientRect().right<=innerWidth));
});
