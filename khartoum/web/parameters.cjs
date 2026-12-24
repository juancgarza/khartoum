const test=require('./harness.cjs');
const {studioTools,withVault}=require('./studio-harness.cjs');
test('Database transactions and worksheet parameters',async ctx=>{
  const {p,run,assert,press}=ctx;
  const {studio,modal,byName,button,submit,label,fill,shown,results,shot}=studioTools(ctx);
  await p.waitForFunction(()=>window.khartoumReady);
  const checks=await run(()=>{
    change(()=>{
      const s=book.sheets[1];
      ["O'Hara; -- ", '=2*21', '=TRUE', '=FALSE',"'0002",'=1/0'].forEach((val,i)=>put(s,4,i+1,val));
    });
    const sample=sqlRequest("-- preface\n SELECT '@{Ghost!A1};x''y', @{Horses!E2:E6} /* ;,@{Ghost!B3} */ , @{Horses!E9};");
    let error;
    try{sqlRequest("SELECT @{Horses!E7}")}catch(e){error=e.message}
    return {sample,error};
  });
  assert.equal(checks.sample.sql,"SELECT '@{Ghost!A1};x''y', ?,?,?,?,?   , ?");
  assert.deepEqual(checks.sample.params,["O'Hara; -- ",42,1,0,'0002',null]);
  assert.match(checks.error,/E7.*#DIV\/0!/);
  await p.click('#studioButton');await results();
  const editor=label('SQL statement');
  await editor.fill('SELECT Horse, Age FROM Horses WHERE Age >= ');
  await button('Insert cell parameter');
  await label('Parameter sheet',modal).selectOption('1');
  await fill('Cell or range','B2');
  await shot('sql-bind');
  await submit('Insert parameter');
  assert((await editor.inputValue()).endsWith('>= @{Horses!B2}'));
  await button('Run query');
  assert.deepEqual(await results(),[['Khartoum','8'],['Atlas','10']]);
  await editor.fill('SELECT Horse FROM Horses WHERE Horse IN (@{Horses!A2:A3}) ORDER BY Horse');
  await button('Run query');
  assert.deepEqual(await results(),[['Juniper'],['Khartoum']]);
  await button('Link to sheet');
  await p.waitForFunction(()=>current().query?.source==='sheets');
  await run(async()=>{
    change(()=>put(book.sheets[1],0,2,'Dark Star'));
    await refreshQueries()
  });
  assert.equal(await run(()=>valueAt(0,1)),'Dark Star');
  const query=await run(()=>{
    const s=current();
    switchTo(1);
    selectRect([0,1,0,1]);shiftGrid("row",false);
    return s.query.sql;
  });
  assert.match(query,/Horses!A3:A4/);
  await run(()=>refreshQueries(book.sheets));
  for(const source of ['local','server']){
    const transactions=async()=>{
      await run(source=>dataStudio("sql",{source}),source);
      await shown('.studio-results .studio-empty');
      const program=[
        "-- semicolons in literals, captions and comments ;",
        "CREATE TABLE sales(id INTEGER PRIMARY KEY, name TEXT UNIQUE, value REAL);",
        "INSERT INTO sales(name,value) VALUES('Hay; straw',12.5) RETURNING id,name,value;",
        "INSERT INTO sales(name,value) VALUES(@{Horses!A2},@{Horses!B2}) RETURNING name,value;",
        "SELECT id, name, value FROM sales ORDER BY id;"
      ].join("\n");
      await editor.fill(program);
      await button('Run transaction');await submit('Run transaction');
      assert.deepEqual(await results(),[['1','Hay; straw','12.5'],['2','Khartoum','8']]);
      const picker=label('Statement result');
      await picker.selectOption('1');
      assert.deepEqual(await results(),[['1','Hay; straw','12.5']]);
      assert(!await byName(studio,'Link to sheet').isVisible());
      await shot('sql-batch');
      await editor.fill("UPDATE sales SET value = 100; INSERT INTO sales(id) VALUES(1);");
      await button('Run transaction');await byName(modal,'Run transaction').click();
      await modal.locator('.studio-problem:not(:empty)').waitFor();await byName(modal,'Close').click();
      await editor.fill("UPDATE sales SET value = value + 1 WHERE id = 1 RETURNING name, value");
      await button('Run transaction');await submit('Run transaction');
      assert.deepEqual(await results(),[['Hay; straw','13.5']]);
      await editor.fill("-- leading comment\nSELECT name FROM sales WHERE value > @{Horses!B2}");
      await press('Control+Enter');
      assert.deepEqual(await results(),[['Hay; straw']]);
      await button("Close data studio");await p.waitForSelector('#studio',{state:'detached'});
    };
    if(source==='server'){
      await withVault(async url=>{await p.goto(url);await p.waitForFunction(()=>window.khartoumReady);await transactions()});
    }else{
      // Restore the address used by both copies of the transaction fixture.
      await p.click('#undo');await p.click('#undo');await transactions()
    }
  }
}).catch(e=>{console.error(e);process.exitCode=1});
