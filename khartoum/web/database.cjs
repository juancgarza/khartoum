const {execFileSync}=require('node:child_process');
const test=require('./harness.cjs');
const {studioTools}=require('./studio-harness.cjs');

test('Offline Blood SQL and linked worksheets',async ctx=>{
  const {p,assert,run,press,openFile}=ctx;
  const {studio,button,modal,byName,submit,label,fill,shown,results,download,shot,choose}=studioTools(ctx);
  await p.waitForFunction(()=>window.khartoumReady);
  await p.click('#studioButton');
  const expenses=await results();
  assert.equal(expenses.length,8);
  assert.deepEqual(expenses[0],['Boarding','1800','1800','1800','11250']);
  assert.deepEqual(expenses.at(-1),['Insurance','210','210','210','1260']);
  assert.equal(await run(async()=>WebAssembly.Module.imports(await databaseModule).length),0);
  await shot('studio');
  await button('Inventory');
  const inventory=await results();
  assert.deepEqual(inventory[0],['Hay bales','32','14.5','464']);
  const editor=label('SQL statement');
  await editor.fill('SELECT i."Item", h."Horse", i."Total" AS cost FROM "Inventory" i JOIN "Horses" h ON i.rowid = h.rowid ORDER BY cost DESC');
  await press('Control+Enter');
  const joined=await results();
  assert.deepEqual(joined,[['Feed bags','Juniper','558'],['Hay bales','Khartoum','464'],['Saddle pads','Atlas','312']]);
  await button('Save query');await fill('Query name','Inventory by horse');await submit('Save query');
  await button('Chart');
  await shown('.studio-chart-canvas svg');
  await shot('sql-chart');
  await button('Link to sheet');
  await p.waitForFunction(()=>current().query?.source==='sheets');
  assert.equal(await run(()=>current().plots[0].fields.join(',')),'0,2');
  assert.equal(await run(()=>valueAt(2,0)),'cost');
  await run(()=>change(()=>{
    put(current(),4,1,'=C2*2');
    put(book.sheets[2],1,1,'100')
  }));
  assert.equal(await run(()=>valueAt(4,1)),'1116');
  await p.click('#refreshLink');
  await p.waitForFunction(()=>!refreshingQueries);
  assert.equal(await run(()=>valueAt(4,1)),'2900');
  await p.click('#undo');
  assert.equal(await run(()=>valueAt(4,1)),'1116');
  await p.click('#redo');
  await run(()=>change(()=>{
    put(current(),2,4,'=20+22');
    put(book.sheets[2],0,4,'Saddle');put(book.sheets[2],3,4,'123');
    put(book.sheets[1],0,4,'Eclipse');
  }));
  const message=await run(async()=>{try{await refreshQueries()}catch(e){return e.message}});
  assert.match(message,/C5/);
  assert.equal(await run(()=>valueAt(2,4)),'42');
  await run(()=>change(()=>put(current(),2,4,'')));
  await run(()=>refreshQueries());
  assert.equal(await run(()=>current().plots[0].d),4);
  assert.equal(await run(()=>valueAt(0,4)),'Saddle');
  await shot('linked-sheet');
  await run(()=>{switchTo(2);a={x:0,y:0};b={x:3,y:3}});
  await p.click('#studioButton');await results();
  await button('Import range');
  assert.equal(await label('Input range',modal).inputValue(),'A1:D4');
  await fill('Table name','Prices "24"');
  await submit('Import range');
  const imported=await results();
  assert.deepEqual(imported,[['Hay bales','100','14.5','1450'],...inventory.slice(1)]);
  assert.equal(await label('Data source').inputValue(),'local');
  const stmt='UPDATE "Prices ""24""" SET "Total" = "Total" + 5';
  await editor.fill(stmt);
  await button('Run transaction');
  await byName(modal,'Close').click();
  assert.equal(await run(async()=> (await databaseCall('local','query',{sql:'SELECT sum("Total") FROM "Prices ""24"""'})).rows[0][0]),2320);
  await button('Run transaction');await submit('Run transaction');
  await shown('.studio-results .studio-empty');
  const bytes=await download('Save .sqlite');
  execFileSync('python3',['-c',String.raw`
import sqlite3,sys
db=sqlite3.connect(':memory:')
db.deserialize(sys.stdin.buffer.read())
assert db.execute('PRAGMA integrity_check').fetchone()==('ok',)
assert db.execute('select sum(Total) from "Prices ""24"""').fetchone()==(2335,)
`],{input:bytes});
  await button('Load sample');assert.equal((await results()).length,4);
  await editor.fill("SELECT 'ABC' AS category, 12 AS qty, '=1+2' AS danger, NULL AS missing, x'00ff' AS raw");
  await button('Run query');assert.deepEqual(await results(),[['ABC','12','=1+2','NULL','base64:AP8=']]);
  const csv=(await download('Download results as CSV')).toString();
  assert.match(csv,/'=1\+2/);
  await button('Add values as a new sheet');
  assert.equal(await run(()=>valueAt(2,1)),'=1+2');
  assert.equal(await run(()=>valueAt(4,1)),'base64:AP8=');
  const rawBook=await run(()=>serializeBook());
  await openFile('Roundtrip.khartoum',Buffer.from(rawBook));
  await p.waitForFunction(()=>document.getElementById('toast').textContent.includes('Opened'));
  assert.equal(await run(async()=>(await databaseCall('local','query',{sql:'SELECT COUNT(*) FROM stable_sales'})).rows[0][0]),12);
  await p.click('#studioButton');await results();
  await button('Inventory by horse');
  await shown('.studio-empty');
  assert.equal(await studio.locator('.sql-table').count(),0);
  await button('Run query');assert.equal((await results()).length,4);

  const fixture=execFileSync('python3',['-c',String.raw`
import sqlite3,sys
db=sqlite3.connect(':memory:')
db.executescript("CREATE TABLE horse (name text, value integer); INSERT INTO horse VALUES ('Atlas',42),('Khartoum',61);")
sys.stdout.buffer.write(db.serialize())
`]);
  await choose('Open SQLite','from-python.sqlite',fixture);
  await submit('Open database');
  assert.deepEqual(await results(),[['Atlas','42'],['Khartoum','61']]);
  await choose('Open SQLite','bad.sqlite',Buffer.from('guess'));
  await byName(modal,'Open database').click();
  await modal.locator('.studio-problem').getByText(/not a SQLite/).waitFor();
  await byName(modal,'Cancel').click();
  assert.deepEqual(await download('Save .sqlite'),fixture);
  await button('Buckets');
  await shown('.studio-launch');
  await button('SQL');await results();
  await p.setViewportSize({width:390,height:820});
  await shot('studio-small');
  await button('Show sources');
  assert(await studio.locator('.studio-rail').isVisible());
  await shot('rail-small');
  await button('Horses');await results();
  assert(!await studio.locator('.studio-rail').isVisible());
  assert(await run(()=>document.querySelector('.studio-area').scrollWidth<=document.querySelector('.studio-area').clientWidth));
  await press('Escape');await p.waitForSelector('#studio',{state:'detached'});
  await shot('sheet-small');
}).catch(e=>{console.error(e);process.exitCode=1});
