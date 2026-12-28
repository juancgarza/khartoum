'use strict';
const fs=require('node:fs'),path=require('node:path'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Navigation pane, keyboard search, workbook objects and hidden sheets',
async({p,run,assert,press,go,menu,exportFile,openFile})=>{
  const nav=p.getByRole('complementary',{name:'Navigation',exact:true});
  const tree=nav.getByRole('tree'),search=nav.getByRole('searchbox'),type=nav.getByLabel('Filter by type');
  const item=label=>nav.getByText(label,{exact:true}).and(nav.locator('.nav-title'));
  const shot=async name=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-nav-'+name+'.png'})};
  const state=()=>run(()=>[current().name,$('address').value,document.activeElement?.id]);
  const active=()=>tree.evaluate(el=>document.getElementById(el.getAttribute('aria-activedescendant'))?.querySelector('.nav-title').textContent);
  const jump=async query=>{await search.fill(query);await press('Enter')};
  const command=async()=>{await press('F1');await p.getByRole('combobox',{name:'Find command'}).fill('navigation pane');await press('Enter');await nav.waitFor()};
  const close=async()=>{await nav.getByRole('button',{name:'Close Navigation'}).click();await nav.waitFor({state:'detached'})};
  const context=async(label,key)=>{
    await item(label).click({button:'right'});
    await p.locator('#menu').getByRole('button',{name:key,exact:true}).click();
  };
  const dlg=p.locator('dialog[open]').last();
  const confirm=async name=>{await dlg.getByRole('button',{name,exact:true}).click();await dlg.waitFor({state:'hidden'})};
  const rename=async value=>{await dlg.getByLabel('Name',{exact:true}).fill(value);await confirm('Rename')};
  await run(()=>{
    const orders=sheet("Barn's sales",[['Item','Cases','Dollars'],['Rope','1','30'],['Hay','3','120'],['Saddle','1','390']]);
    put(orders,2,1501,'=SEQUENCE(3,2)');
    const board=sheet('Dashboard',[['Opening week']]);
    const hidden=sheet('Archive',[['Do not preview']]);hidden.hidden='hidden';
    const system=sheet('Internal use');system.hidden='veryHidden';
    const data={name:'Stock',index:0,sheets:[orders,board,hidden,system],names:[
      {name:'OrderTotals',scope:null,formula:"'Barn''s sales'!$C$2:$C$4"},
      {name:'Remote',scope:0,formula:'$C$1502:$D$1504'},
      {name:'BothEnds',scope:0,formula:'$A$2,$A$4'},
      {name:'Constant',scope:null,formula:'2+2'},
      {name:'PrivateName',scope:null,formula:'Archive!$A$1'},
      {name:'HiddenName',scope:0,hidden:true,formula:'$A$3'}
    ]};
    const canvas=document.createElement('canvas');canvas.width=140;canvas.height=82;
    const c=canvas.getContext('2d');c.fillStyle='#ae1339';c.fillRect(0,0,140,82);
    const key=registerPicture(data,{type:'png',data:canvas.toDataURL().split(',')[1]});
    board.drawings=[{key,x:2,y:17,dx:0,dy:0,width:140,height:82,alt:'House stamp'}];
    loadBook(data);createTable([0,0,2,3],'SalesOrders');
    const source={sheet:orders.name,table:'SalesOrders',range:[0,0,2,3]};
    putPivot(buildPivotLayout({name:'Revenue',source,rowFields:['Item'],colFields:[],pages:[],values:[pivotValue('Dollars','SUM')],totals:true}));
    switchTo(1);select(1,2);
  });
  await menu('Insert','PivotChart…');
  await dlg.getByLabel('Chart title').fill('Sales by item');
  await dlg.locator('button.primary').click();await dlg.waitFor({state:'hidden'});
  assert.equal(await run(()=>current().plots[0].pivot),'Revenue');
  const saved=await run(()=>serializeBook());
  await menu('View','Navigation…');await nav.waitFor();await shot('start');
  assert.equal(await run(()=>document.activeElement.id),'navigationSearch');
  assert.equal(await tree.locator('[aria-level="1"]').count(),4);
  assert.equal(await item('Archive').count(),1);
  await nav.getByRole('button',{name:'Expand all sheets'}).click();
  assert.doesNotMatch(await tree.innerText(),/Internal use|Do not preview|PrivateName|HiddenName|Constant/);
  assert.equal(await run(()=>serializeBook()),saved);
  await search.fill('not an object');assert.equal(await tree.isHidden(),true);
  await press('Escape');assert.equal(await tree.isVisible(),true);
  await nav.getByRole('button',{name:'Collapse all sheets'}).click();await tree.focus();
  await press('Home');assert.equal(await active(),"Barn's sales");
  await press('ArrowRight');await press('ArrowRight');assert.equal(await active(),'SalesOrders');
  await press('ArrowLeft');assert.equal(await active(),"Barn's sales");
  await press('End');assert.equal(await active(),'Pivot');
  await search.fill('order');await press('ArrowDown');await press('Enter');
  assert.deepEqual(await state(),["Barn's sales",'A1:C4','grid']);
  await press('F6');assert.equal(await run(()=>document.activeElement.id),'navigationSearch');
  await jump('ORDERtotals');assert.deepEqual(await state(),["Barn's sales",'C2:C4','grid']);
  await jump('BothEnds');assert.equal(await run(()=>activeAreas().ids.length),2);
  await jump('Remote');assert.deepEqual(await state(),["Barn's sales",'C1502:D1504','grid']);
  await search.fill('');await type.selectOption('range');
  assert.equal(await item('C1502:D1504').count(),1);
  await type.selectOption('plot');await item('Sales by item').click();
  assert.deepEqual(await run(()=>[current().name,document.activeElement.dataset.plot]),['Dashboard','0']);
  await type.selectOption('');await search.fill('revenue');await press('ArrowDown');await press('F2');
  await rename('Sales overview');
  assert.deepEqual(await run(()=>[model.pivots.at(-1)[0].name,current().plots[0].pivot,plotData(current(),current().plots[0]).series[0].data]),
    ['Sales overview','Sales overview',[30,120,390]]);
  await jump('Sales overview');assert.equal((await state())[0],'Pivot');
  await search.fill('House stamp');await press('Enter');
  assert.equal(await run(()=>document.activeElement.dataset.drawing),'0');
  await context('House stamp','Rename…');await rename('Entrance sign');
  await search.fill('Sales by item');await press('ArrowDown');await press('Shift+F10');await press('Enter');
  await rename('Daily takings');await search.fill('');await shot('objects');
  await context('Daily takings','Hide');await context('Entrance sign','Hide');
  assert.equal(await p.locator('#charts [data-plot],#charts [data-drawing]').count(),0);
  const objects=()=>run(()=>{
    const s=book.sheets[1],plot=s.plots[0],picture=s.drawings[0];
    const plan=printPlan('sheet',printPreferences(s)),page=renderPaper(plan,0);
    return [plot.objectName,plot.title,plot.pivot,plot.hidden,picture.objectName,picture.alt,picture.hidden,page.querySelectorAll('.plot-svg,img').length];
  });
  const expected=['Daily takings','Sales by item','Sales overview',true,'Entrance sign','House stamp',true,0];
  assert.deepEqual(await objects(),expected);
  await close();
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(path.join(process.env.AUDIT_OUT,'Navigation.xlsx'),bytes);
  const drawing=strFromU8(unzipSync(bytes)['xl/drawings/drawing2.xml']);
  for(const text of ['Daily takings','Sales by item','Entrance sign','House stamp'])assert(drawing.includes(text));
  assert.equal(drawing.match(/ hidden="1"/g).length,2);
  await openFile('Navigation.xlsx',bytes);await p.waitForFunction(()=>book.name==='Navigation');
  assert.deepEqual(await objects(),expected);
  await command();await context('Entrance sign','Show');await context('Daily takings','Show');
  assert.equal(await p.locator('#charts [data-plot],#charts [data-drawing]').count(),2);
  await item('Daily takings').click();
  await p.locator('#charts [data-plot="0"]').click({button:'right'});
  await p.locator('#menu').getByRole('button',{name:'Duplicate chart'}).click();
  await item('Daily takings 2').waitFor();
  assert.deepEqual(await run(()=>current().plots.map(p=>[p.objectName,p.title])),
    [['Daily takings','Sales by item'],['Daily takings 2','Sales by item']]);
  await press('Control+z');assert.equal(await item('Daily takings 2').count(),0);
  await context('Daily takings','Delete…');await confirm('Delete');
  assert.equal(await item('Daily takings').count(),0);await press('Control+z');assert.equal(await item('Daily takings').count(),1);
  await item('Archive').click();await confirm('Unhide');assert.equal((await state())[0],'Archive');
  await press('Control+z');assert.equal(await run(()=>book.sheets[2].hidden),'hidden');
  await run(()=>change(()=>{book.structure={lockStructure:true}},true));
  await item('Archive').click();await dlg.getByRole('button',{name:'Unhide'}).click();
  assert.match(await dlg.locator('.problem').innerText(),/Unprotect/);await press('Escape');
  assert.equal(await run(()=>book.sheets[2].hidden),'hidden');
  await close();await menu('View','Status bar…');await dlg.getByLabel('Sheet number').check();await confirm('Apply');
  await p.locator('#sheetCount').click();await p.locator('#menu').getByRole('button',{name:'Pivot',exact:true}).click();
  assert.equal(await nav.isVisible(),true);
  assert.equal(await p.locator('#sheetCount').innerText(),'Sheet 3 of 3');
  await press('Escape');await nav.waitFor({state:'detached'});
  await run(()=>{loadBook(projectorWorkbook());select(6,4)});
  await command();await p.setViewportSize({width:390,height:830});
  await jump('Loan_Life');
  assert.deepEqual(await state(),['Equipment','B4','grid']);
  await shot('phone');
  assert(await run(()=>['viewport','navigationPane','navigationTree'].every((id,i)=>{
    const el=$(id);return el.clientHeight>105&&el.clientWidth>=300&&(!i||el.scrollWidth<=el.clientWidth+1);
  })));
  await search.fill('');await press('Escape');
  assert.equal(await nav.count(),0);
},{offline:true});
