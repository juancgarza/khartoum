const test=require('./harness.cjs');
const {studioTools,withVault}=require('./studio-harness.cjs');
const {execFileSync}=require('node:child_process');

test('Local Vault integration',async context=>{
  const {p,assert,run,press}=context;
  const {studio,button,modal,byName,submit,label,fill,shown,results,download,shot,choose}=studioTools(context);
  const credentials={id:'local-key',secret:'test-secret-for-disposable-store'};
  for(const signed of [false,true]){
    await withVault(async url=>{
      console.log('Testing '+(signed?'signed':'anonymous')+' browser access');
      await p.goto(url+'#objects');
      await studio.waitFor();
      if(signed){
        await studio.locator('.studio-message.failed').waitFor();
        await button('Local credentials');
        await fill('Local access key',credentials.id);
        await fill('Local secret key',credentials.secret);
        await submit('Connect');
      }
      await shown('.studio-empty');
      await button('New bucket');
      await submit('Create bucket');
      assert.match(await studio.locator('.studio-message').innerText(),/Versioning on/);
      const name='Stable budget.khartoum';
      for(const revision of ['1','2']){
        await run(v=>change(()=>put(book.sheets[0],9,0,v)),revision);
        await button('Save workbook');
        await fill('Object key',name);
        await submit('Save object');
      }
      await button('History of '+name);
      await shown('.version-chip.current');
      assert.equal(await studio.locator('.version-chip').count(),2);
      await shot(signed?'versions-signed':'versions');
      const current=await download('Download version '+await studio.locator('.version-chip.current').getAttribute('title'));
      assert.equal(JSON.parse(current).sheets[0].rows[0][9],'2');
      assert(!current.includes(credentials.secret));
      assert(!current.includes(credentials.id));
      await button('Restore');await submit('Restore');
      const copy=await download('Download '+name);
      assert.equal(JSON.parse(copy).sheets[0].rows[0][9],'1');
      await button('Delete '+name);
      await submit('Delete');
      await button('Show version history');
      await shown('.version-chip.deleted');
      assert.equal(await studio.locator('.version-chip').count(),4);
      await byName(studio,'Restore').first().click();await submit('Restore');
      await button('Save workbook');
      await label('File format',modal).selectOption('xlsx');
      await submit('Save object');
      assert.equal((await download('Download Stable budget.xlsx')).subarray(0,2).toString(),'PK');

      const object='café + 1.csv',prefix='data/June & July/',content=Buffer.from('horse,price,note\r\nEclipse,65,=40+2\r\nKhartoum,42,"ok, done"\r\n');
      await choose('Upload files',object,content,'text/csv');
      await fill('Key prefix',prefix);
      await submit('Upload');
      await shot(signed?'bucket-signed':'bucket');
      const key=prefix+object;
      assert.deepEqual(await download('Download '+key),content);
      await button(object);
      await shown('.object-preview');
      assert.match(await studio.locator('.object-preview').textContent(),/Eclipse,65/);
      await shot(signed?'object-signed':'object');
      if(signed){
        assert(!await run(str=>JSON.stringify(localStorage).includes(str),credentials.secret));
        await button('Close data studio');
        await p.waitForSelector('#studio',{state:'detached'});
        await run(()=>dataStudio('objects'));
        await studio.locator('.studio-message.failed').waitFor();
        return;
      }
      await button('Open');await submit('Open');
      await p.waitForFunction(()=>current().name==='café + 1');
      assert.equal(await run(()=>valueAt(2,1)),'=40+2');
      await run(()=>dataStudio('redis'));
      await shown('.key-detail .studio-empty');
      await button('New key');
      await fill('Key','horse:views');await fill('Value','42');await fill('Seconds','600');
      await submit('Create key');await button('Increment');
      await p.waitForFunction(()=>document.querySelector('.object-preview')?.textContent==='43');
      await button('Change expiration');await submit('Save');
      assert.match(await studio.locator('.key-detail').innerText(),/Never/);
      await button('Edit value');
      await fill('Value','999');
      await byName(modal,'Close').click();
      assert.equal(await studio.locator('.key-detail .object-preview').innerText(),'43');
      const commands=['HSET horse:1 name "Dark Star" age 4','ZADD races 18 first 22 second','LPUSH winners "Valiant" "Khartoum"','SADD entries 1 2 3','GET horse:views'];
      for(const cmd of commands){
        await label('Redis command').fill(cmd);await press('Enter');
        await p.waitForFunction(()=>!document.querySelector('.key-terminal button').disabled);
      }
      assert.doesNotMatch(await studio.locator('.key-log').innerText(),/Error/);
      await button('horse:1');await shown('.key-detail .sql-table');
      assert.match(await studio.locator('.key-detail').innerText(),/Dark Star/);
      await shot('redis');
      await button('Query keys in SQL');
      assert.equal((await results()).length,5);
      await button('objects');const stored=await results();
      assert(stored.some(r=>r.includes(key)));
      await button('events');assert((await results()).length>=5);
      await label('Data source').selectOption('server');
      await shown('.studio-empty');
      await byName(studio.locator('.studio-area'),'Load sample').click();
      const rows=await results();assert.equal(rows.length,4);
      await shot('server-sql');
      const db=await download('Save .sqlite');
      execFileSync('python3',['-c', "import sqlite3,sys; db=sqlite3.connect(':memory:'); db.deserialize(sys.stdin.buffer.read()); assert db.execute('select count(*) from stable_sales').fetchone()==(12,); assert db.execute('pragma integrity_check').fetchone()==('ok',)"],{input:db});
      await button('Link to sheet');
      await p.waitForFunction(()=>current().query?.source==='server');
      const updated=await run(async()=>{
        await vaultAPI('execute',{sql:'UPDATE stable_sales SET price = price * 2'});
        await refreshQueries();return valueAt(3,1)
      });
      assert.equal(+updated,2*Number(rows[0][3]));
    },signed?credentials:null)
  }
}).catch(e=>{console.error(e);process.exitCode=1})
