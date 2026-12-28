'use strict';
const fs=require('node:fs'),{unzipSync,strFromU8}=require('fflate');
require('./harness.cjs')('Custom views, filters, print settings, live totals and worksheet positions',async({p,run,press,go,click,menu,assert,exportFile,openFile})=>{
  await p.waitForFunction(()=>window.khartoumReady);
  const tab=i=>p.locator('#tabs [data-sheet="'+i+'"]');
  const open=()=>menu('View','Custom views…');
  const dialog=name=>p.getByRole('dialog',{name,exact:true});
  const choose=dialog('Custom views'),list=choose.getByLabel('Saved views',{exact:true});
  const add=dialog('Add a view');
  const button=(panel,name)=>panel.getByRole('button',{name,exact:true}).click();
  const show=async name=>{await open();await list.selectOption({label:name});await button(choose,'Show')};
  const shot=async name=>{if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-view-'+name+'.png'})};
  const state=()=>run(()=>[current().name,zoom,!!current().hideGrid,!!current().hideZeros,
    current().freezeRows||0,selectionAreas().map(r=>selectionAddress(r)),current().print?.orientation,
    current().page?.areas,current().hiddenCols||[],current().hiddenRows||[],
    Array.from(model.filteredRows[1]),model.getCell(0,1,1)?.text]);
  await run(()=>{
    const s=sheet("Gate, O'Brien",[['Day','Gate','Seats','Revenue'],['Mon','Red','5','500'],['Tue','Red','6','600'],
      ['Wed','Black','7','700'],['Thu','Red','8','800'],['Fri','Black','9','900']]);
    s.autoFilter=[0,0,3,5];
    loadBook({name:'Sales',index:1,sheets:[sheet('Totals',[["=SUBTOTAL(109,'Gate, O''Brien'!D2:D6)"]]),s]});
    updateFilter(1,{op:'eq',text:'Red'});
    change(()=>{
      const s=current();
      s.freezeRows=1;s.freezeCols=1;s.zoom=125;s.hideGrid=true;s.hideZeros=true;
      s.hiddenRows=[2];s.hiddenCols=[2,4,5];
      s.print={orientation:'landscape',fit:'actual',grid:true,charts:false};
      s.page={areas:[[0,0,3,5],[6,0,7,3]],rows:[0,0],columns:[0,0],rowBreaks:[3],colBreaks:[2],
        scale:90,headers:{oddHeader:'&CWeekly &A',oddFooter:'&R&P / &N'},margins:{...defaultMargins,left:.85}};
    });
  });
  await go('A2:B2,D5');await open();
  await add.getByLabel('View name').fill('Red team');await shot('add');await button(add,'Save view');
  const red=["Gate, O'Brien",125,true,true,1,['A2:B2','D5'],'landscape',[[0,0,3,5],[6,0,7,3]],[2,4,5],[2],[3,5],'1300'];
  assert.deepEqual(await state(),red);
  await run(()=>{
    clearFilters();
    change(()=>{
      const s=current();delete s.hiddenRows;delete s.hiddenCols;delete s.hideGrid;delete s.hideZeros;
      delete s.freezeRows;delete s.freezeCols;delete s.zoom;delete s.page;delete s.autoFilter;
      s.print={orientation:'portrait',fit:'width'};
    });
  });
  await go('D2');await p.keyboard.type('640');await press('Enter');
  assert.equal((await state()).at(-1),'3640');
  await tab(0).click();await go('J240');
  await open();await button(choose,'Add…');
  await add.getByLabel('View name').fill('red team');await button(add,'Save view');
  assert.match(await add.getByRole('alert').innerText(),/already exists/);
  await add.getByLabel('View name').fill('All gates');await button(add,'Save view');
  const all=await run(()=>[firstVisibleIndex(gridState.x),firstVisibleIndex(gridState.y)]);
  assert(all[1]>200);
  await open();await shot('list');await button(choose,'Show');
  red[11]='1440';
  assert.deepEqual(await state(),red);
  await press('Control+z');assert.equal(await run(()=>current().name),'Totals');
  await press('Control+y');assert.equal((await state()).at(-1),'1440');
  await show('All gates');assert.equal(await p.inputValue('#address'),'J240');
  assert.deepEqual(await run(()=>[firstVisibleIndex(gridState.x),firstVisibleIndex(gridState.y)]),all);
  assert.equal((await state()).at(-1),'3640');
  await tab(1).click();
  assert.deepEqual(await run(()=>[current().autoFilter||null,current().page||null]),[null,null]);
  await go('A3');await run(()=>{scale(85);saveCustomView('Reading',false,false)});
  await show('Red team');await show('Reading');
  assert.equal(await run(()=>zoom),85);assert.equal((await state()).at(-1),'1440');
  assert.deepEqual(await run(()=>current().page.areas),red[7]);
  await show('All gates');
  await run(()=>loadBook(JSON.parse(serializeBook())));
  await show('Red team');assert.deepEqual(await state(),red);
  await show('All gates');
  const bytes=await exportFile('Excel workbook (.xlsx)');
  if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Views.xlsx',bytes);
  const files=unzipSync(bytes),wb=strFromU8(files['xl/workbook.xml']),xml=strFromU8(files['xl/worksheets/sheet2.xml']);
  assert.match(wb,/customWorkbookViews/);assert.match(wb,/includeHiddenRowCol="0"/);assert.match(wb,/includePrintSettings="0"/);
  for(const name of ['FilterData','PrintArea','PrintTitles','Rows','Cols'])assert(wb.includes('_.wvu.'+name+'"'));
  assert.match(xml,/customSheetView .*?scale="125"/);assert.match(xml,/sqref="A2:B2 D5"/);
  await openFile('Views.xlsx',bytes);await p.waitForFunction(()=>book.name==='Views');
  assert.deepEqual(await run(()=>[book.customViews.length,book.names.length,book.sheets[1].autoFilter||null,book.sheets[1].print.orientation]),[3,0,null,'portrait']);
  await show('Red team');assert.deepEqual(await state(),red);
  assert.deepEqual(await run(()=>{const s=current(),q=s.page;return [q.columns,q.rows,q.headers.oddHeader,q.margins.left,q.rowBreaks,q.colBreaks,q.scale,s.print.charts]}),[[0,0],[0,0],'&CWeekly &A',.85,[3],[2],90,false]);
  await show('All gates');await tab(1).click();
  await run(()=>{select(0,1);shiftGrid('row',false);select(1,0);shiftGrid('column',false)});
  await show('Red team');
  assert.deepEqual(await run(()=>[current().page.areas,current().hiddenCols,current().hiddenRows,current().filters[0].x,current().autoFilter,selectionAreas()]),
    [[[0,0,4,6],[7,0,8,4]],[3,5,6],[3],2,[0,0,4,6],[[0,2,2,2],[4,5,4,5]]]);
  await open();await list.selectOption({label:'Reading'});await button(choose,'Update from current…');
  const edit=dialog('Update view');
  await edit.getByLabel('View name').fill('New reading');await button(edit,'Update');
  assert.equal(await run(()=>{validateCustomViews(book);return book.customViews[2].name}),'New reading');
  await open();await list.selectOption({label:'New reading'});await button(choose,'Delete');
  assert.deepEqual(await run(()=>book.sheets.map(s=>s.customViews.length)),[2,2]);
  await press('Control+z');assert.equal(await run(()=>book.customViews.length),3);
  await run(()=>{
    const s=sheet('Sales',[['Day','Count'],['Wed','5'],['Thu','6'],['Fri','7']]);
    loadBook({name:'Tables',index:0,sheets:[s]});
    const table=createTable([0,0,1,3],'SalesData');
    updateFilter(1,{op:'gt',text:'5'},table);saveCustomView('Six or more');clearFilters();
    const warnings=new Set(),data=excelBytes(false,warnings);
    if(![...warnings].some(v=>v.includes('tables')))throw Error('Missing Excel table compatibility notice.');
    loadBook(fromExcel(data,'Filtered'));showCustomView(book.customViews[0].id);
  });
  assert.deepEqual(await run(()=>Array.from(model.filteredRows[0])),[1]);
  await p.setViewportSize({width:390,height:800});await open();await shot('phone');
  assert(await choose.evaluate(el=>el.scrollWidth<=el.clientWidth+1));await press('Escape');
  await p.setViewportSize({width:1320,height:884});

  // Optional unmodified sample from contextures.com/excelcustomviewstips.html
  if(process.env.KH_VIEW_SAMPLE){
    await openFile('Regional.xlsx',fs.readFileSync(process.env.KH_VIEW_SAMPLE));
    await p.waitForFunction(()=>book.name==='Regional');
    for(let round=0;round<2;round++){
      assert.equal(await run(()=>book.customViews.length),5);
      for(const [name,count] of [['East',14],['Central',14],['West',14],['ALL',42],['Weekend',12]]){
        await show(name);
        assert.deepEqual(await run(()=>[book.index,42-model.filteredRows[1].size,model.getCell(1,1,8).text,model.getCell(2,1,3).text]),[1,count,name,name]);
      }
      if(!round){
        const data=await exportFile('Excel workbook (.xlsx)');
        if(process.env.AUDIT_OUT)fs.writeFileSync(process.env.AUDIT_OUT+'/Weekend.xlsx',data);
        await openFile('Again.xlsx',data);await p.waitForFunction(()=>book.name==='Again');
      }
    }
  }
});
