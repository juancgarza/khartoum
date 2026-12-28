'use strict';
require('./harness.cjs')('Selection refresh, dependency order, rollback and cancellation',
async({p,run,assert,press,go,menu})=>{
  const toast=()=>p.locator('#toast').textContent();
  async function done(){
    await p.waitForFunction(()=>!refreshingQueries);
    assert.equal(await p.locator('.refresh-status').count(),0);
  }
  const tab=n=>p.locator('#tabs [data-sheet="'+n+'"]').click();
  await run(async()=>{
    loadBook({name:'Door',index:0,sheets:[
      sheet('Orders',[['Venue','Paid'],['Loft','35'],['Opera','60'],['Tower','0']])
    ]});
    const plan={source:{kind:'range',ref:'Orders!A1:B4'},steps:[{op:'filter',fields:['Paid'],mode:'gt',args:['n0']}]};
    addQueryTable(transformResult(await transformationSession().run(plan)),plan,'Sold');
    const summary=(sheet,table,name,totals)=>{
      const source={sheet,range:[0,0,1,2],table};
      putPivot(buildPivotLayout({name,source,totals,rowFields:['Venue'],colFields:[],
        values:[pivotValue('Paid','SUM','Paid')],pages:[],expand:!table}));
    };
    summary('Sold','Sold','Amounts',false);
    const input=current().name;
    summary(input,undefined,'Rollup',true);
    // Reverse the reports so a refresh in tab order would be stale.
    moveSheet(3,2);
    switchTo(0);change(()=>put(current(),1,3,'40'));select(1,3);
  });
  const read=()=>run(()=>{
    const cell=(i,y)=>model.getCell(i,y,2)?.text||'';
    return [cell(0,4),cell(1,4),cell(3,4),cell(2,4),cell(2,5),cell(2,6)];
  });
  const original=['40','','','95','',''];
  assert.deepEqual(await read(),original);
  await press('Alt+F5');assert.match(await toast(),/Select a linked/);
  await tab(1);await go('B2');await press('Alt+F5');await done();
  assert.equal(await toast(),'Refreshed 1 linked result');
  assert.deepEqual(await read(),['40','40','','95','','']);
  await tab(3);await go('B2');await press('Alt+F5');await done();
  assert.deepEqual(await read(),['40','40','40','95','','']);
  await press('Control+z');await press('Control+z');
  assert.deepEqual(await read(),original);
  const value=()=>run(()=>[serializeBook(),undo.length]);
  // Block the last result. The first query and report must also roll back.
  await run(()=>change(()=>put(book.sheets[2],0,4,'Reserved')));
  const before=await value();
  await go('A1');await press('Control+Alt+F5');await done();
  assert.match(await toast(),/Rollup.*A5/);
  assert.deepEqual(await value(),before);
  await press('Control+z');const start=await value();
  await menu('Data','Refresh All');await done();
  assert.equal(await toast(),'Refreshed 1 linked result and 2 PivotTables');
  const updated=['40','40','40','40','135',''];
  assert.deepEqual(await read(),updated);
  await press('Control+z');assert.deepEqual(await value(),start);
  await press('Control+y');assert.deepEqual(await read(),updated);
  await press('Control+z');await press('Control+Alt+F5');await done();
  assert.deepEqual(await read(),updated);
  await run(()=>change(()=>put(book.sheets[0],1,1,'56')));
  const edited=await value();
  // Stall a real worker's first submission. Esc and the button should both
  // terminate it, even though it has not yet produced a message.
  await run(()=>{
    const Native=window.Worker;
    window.jobsStopped=0;
    window.Worker=class extends Native{
      postMessage(){}
      terminate(){window.jobsStopped++;super.terminate()}
    };
    window.restoreWorker=()=>{window.Worker=Native};
  });
  const status=p.locator('.refresh-status');
  for(const keyboard of [true,false]){
    if(!keyboard)await p.setViewportSize({width:390,height:844});
    await press('Control+Alt+F5');await status.waitFor();
    assert.match(await status.getByRole('status').innerText(),/Sold · 1 of 1/);
    assert.equal(await status.evaluate(el=>el.scrollWidth<=el.clientWidth),true);
    assert.equal(await status.getByRole('button').evaluate(el=>{
      const r=el.getBoundingClientRect();
      return el.contains(document.elementFromPoint(r.x+r.width/2,r.y+r.height/2));
    }),true);
    if(process.env.SHOTS)await p.screenshot({path:'/tmp/kh-refresh-'+(keyboard?'desk':'phone')+'.png'});
    if(keyboard)await press('Escape');else await status.getByRole('button',{name:'Cancel refresh'}).click();
    await done();assert.equal(await toast(),'Refresh canceled.');assert.deepEqual(await value(),edited);
  }
  assert.equal(await run(()=>{window.restoreWorker();return window.jobsStopped}),2);
  await press('Control+Alt+F5');await done();
  assert.deepEqual(await read(),['40','40','40','40','156','']);
  await run(()=>{change(()=>{delete book.sheets[1].tables[0].queryName;put(book.sheets[1],0,1,'Main')});select(0,0)});
  await press('Control+Alt+F5');await done();
  assert.equal(await toast(),'Refreshed 2 PivotTables');
  assert.equal(await run(()=>model.getCell(2,2,1).text),'Main');
  await run(()=>{change(()=>{book.sheets[3].pivotViews[0].source={sheet:book.sheets[2].name,range:[0,0,1,3]}})});
  const cycle=await value();
  await press('Control+Alt+F5');await done();
  assert.match(await toast(),/Circular PivotTable/);assert.deepEqual(await value(),cycle);
},{offline:true});
