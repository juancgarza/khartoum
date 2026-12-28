'use strict';
const {studioTools,withVault}=require('./studio-harness.cjs');
require('./harness.cjs')('Dashboard follows a real Vault SQL topic source, pauses and undoes a session',async ctx=>{
  const {p,assert,run,menu}=ctx;
  const {modal,label,submit}=studioTools(ctx);
  await withVault(async url=>{
    await p.goto(url);await p.waitForFunction(()=>window.khartoumReady);
    await run(async()=>{
      const sql="CREATE TABLE quotes (Topic TEXT, Value REAL);INSERT INTO quotes VALUES ('North',17.25),('West',6)";
      await databaseCall('server','execute',sqlRequest(sql,true));
      const query={sql:'SELECT Topic, Value FROM quotes ORDER BY rowid',source:'server'};
      const data=await databaseCall('server','query',sqlRequest(query.sql));
      const ticks=sheet('Ticks',queryRows(data));ticks.query=linkFor(query,data);
      const view=sheet('Dashboard',[['=RTD("Khartoum",,"North")','=RTD("Khartoum",,"West")','=SUM(A1:B1)']]);
      loadBook({name:'Local feed',index:0,names:[{name:'KH_RealTime',hidden:true,scope:null,formula:'Ticks!$A$1:$B$3'}],sheets:[view,ticks]});
    });
    assert.deepEqual(await run(()=>[valueAt(2,0),!!liveLink]),['23.25',false]);
    const changeQuote=number=>run(async number=>{
      await databaseCall('server','execute',sqlRequest("INSERT INTO quotes VALUES ('North',"+number+")",true));
    },number);
    await changeQuote(18);
    await menu('Data','Follow RTD source…');
    assert.match(await modal.locator('pre').textContent(),/FROM quotes/);
    await label('Update interval',modal).selectOption('2');await submit('Start live updates');
    await p.waitForFunction(()=>valueAt(2,0)==='24');
    assert.equal(await run(()=>current().name),'Dashboard');
    await changeQuote(24);await p.waitForFunction(()=>valueAt(2,0)==='30');
    assert.equal(await run(()=>feedBinding(feeds[1]).formula),'Ticks!$A$1:$B$5');
    await p.click('#followLink');assert.equal(await run(()=>!!liveLink),false);
    await p.click('#undo');
    assert.equal(await run(()=>valueAt(2,0)),'23.25');
    assert.equal(await run(()=>feedBinding(feeds[1]).formula),'Ticks!$A$1:$B$3');
    await p.click('#redo');assert.equal(await run(()=>valueAt(2,0)),'30');
    await p.reload();await p.waitForFunction(()=>window.khartoumReady);
    assert.equal(await run(()=>!!liveLink),false);
  });
});
