const test=require('./harness.cjs');
const {studioTools,withVault}=require('./studio-harness.cjs');
test('Signed bucket queries, snapshots, tags and links',async ctx=>{
  const {p,assert,run}=ctx;
  const {studio,button,modal,submit,label,fill,shown,results,shot}=studioTools(ctx);
  const credentials={id:'bucket-desk',secret:'test-secret-only-for-disposable-store'};
  const bucket="horse-sheets";
  const connect=async()=>{
    await fill('Local access key',credentials.id);
    await fill('Local secret key',credentials.secret);
    await submit('Connect');
  };
  const begin=async()=>{
    await studio.locator('.studio-message.failed').waitFor();
    await button('Local credentials');await connect();
  };
  const put=async data=>run(async({data,credentials,bucket})=>{
    for(const [key,text] of Object.entries(data)){
      await s3Call({credentials},'PUT',objectPath(bucket,key),{},text,{'content-type':'text/plain'});
    }
  },{credentials,data,bucket});
  await withVault(async url=>{
    await p.goto(url+'#objects');
    await begin();
    await button('New bucket');await submit('Create bucket');
    await button('Bucket tags');
    await fill('Tag name','Office');await fill('Tag value','Design & Research');await submit('Save tags');
    await put({
      'orders/a.csv':'Horse,units,price,id,note\nKhartoum,2,3,001,=40+2\n',
      'orders/b.json':'[{"Horse":"Juniper","id":9007199254740993,"units":4,"price":5.5,"note":"el café"}]',
      'orders/c.jsonl':'{"units":8,"Horse":"Atlas","price":6,"id":"003","more":{"x":42}}\n',
      'orders/d.tsv':'Horse\tunits\tprice\tid\nKhartoum\t1\t3\t004\n',
      'orders/readme.md':'Nothing here',
      'other/x.csv':'secret\nprivate\n'
    });
    await button('Refresh buckets');await button('orders/');await button('a.csv');
    await shown('.object-preview');await button('Edit tags');
    const special='R&D "Stable" <north> 🐎';
    await fill('Tag name','project');await fill('Tag value',special);await submit('Save tags');
    assert.equal(await studio.locator('.tag-preview').textContent(),'project = '+special);
    await shot('object-tag');
    await button('Copy object');await fill('New key','archive/A & B.csv');await submit('Copy');
    await button('A & B.csv');await shown('.tag-preview');
    assert.equal(await studio.locator('.tag-preview').textContent(),'project = '+special);
    await button('Back to bucket');await button('Parent folder');await button('orders/');
    await button('Query files');
    await modal.getByLabel('Include workbook sheets for joins').check();
    await submit('Open SQL');
    const files=await results();
    assert.equal(files.length,4);
    assert.equal(await label('Data source').inputValue(),'objects');
    assert.deepEqual(files[0].slice(0,5),['Khartoum','2','3','001','=40+2']);
    assert(files[1].includes('9007199254740993'));
    assert(files[2].includes('{"x":42}'));
    assert(files[0].includes('orders/a.csv'));
    const pinned=files[0].at(-1);
    await button('File summary');assert.equal((await results()).length,4);
    const sql='SELECT f.Horse, h.Age, SUM(f.units * f.price) AS revenue\nFROM files f JOIN Horses h ON f.Horse = h.Horse\nGROUP BY f.Horse, h.Age ORDER BY revenue DESC';
    await label('SQL statement').fill(sql);await button('Run query');
    const joined=await results();
    assert.deepEqual(joined.map(r=>[r[0],+r[1],+r[2]]),[['Atlas',10,48],['Juniper',6,22],['Khartoum',8,9]]);
    await shot('s3-query');
    await button('Save query');await fill('Query name','Order totals');await submit('Save query');
    await button('Link to sheet');await p.waitForFunction(()=>current().query?.source==='objects');
    const saved=await run(()=>serializeBook());
    assert(!saved.includes(credentials.id)&&!saved.includes(credentials.secret));
    assert.deepEqual(JSON.parse(saved).queries[0].dataset,{bucket,prefix:'orders/',sheets:true});
    await run(str=>loadBook(JSON.parse(str)),saved);
    await put({'orders/a.csv':'Horse,units,price,id,note\nKhartoum,12,10,001,ok\n'});
    await p.click('#refreshLink');await connect();
    assert.equal(await run(()=>valueAt(0,1)),'Khartoum');
    assert.equal(+await run(()=>valueAt(2,1)),123);
    assert(!await run(secret=>JSON.stringify(localStorage).includes(secret),credentials.secret));
    await run(()=>dataStudio('sql',{source:current().query.source,saved:{...current().query,name:current().name}}));
    await shown('.studio-empty');
    await label('SQL statement').fill(sql+'\nLIMIT 2');
    await button('Run query');await button('Sign requests');await connect();
    assert.equal((await results()).length,2);await button('Update link');
    await p.waitForFunction(()=>current().query.height===3);
    assert.equal(await run(()=>valueAt(0,3)),'');
    await run(()=>dataStudio('objects'));await begin();
    await button('orders/');await button('History of orders/a.csv');
    await shown('.version-chip.current');
    await studio.getByRole('button',{name:'orders/a.csv',exact:true}).last().click();
    await button('Query file');await submit('Open SQL');
    const old=await results();
    assert.equal(old[0].at(-1),pinned);assert.equal(old[0][1],'2');
    await button('Link to sheet');
    await p.waitForFunction(()=>current().query?.dataset?.version);
    await p.click('#refreshLink');await connect();
    assert.equal(await run(()=>valueAt(4,1)),'=40+2');
    assert.equal(await run(()=>current().query.dataset.version),pinned);
    await run(()=>dataStudio('sql',{source:"catalog",table:"tags"}));
    const tags=await results();
    assert.deepEqual(tags.map(r=>r.slice(0,4)),[[bucket,'archive/A & B.csv','project',special]]);
    await button('bucket_tags');
    assert.deepEqual(await results(),[[bucket,'Office','Design & Research']]);
    await button('Close data studio');
    await p.waitForSelector('#studio',{state:'detached'});
    const issues=await run(async()=>{
      const msg=fn=>{try{fn();return ""}catch(e){return e.message}};
      const read=(name,text)=>fileRecords(name,text,x=>x,()=>{});
      return [
        msg(()=>read("bad.csv","id,qty\n1\n")),
        msg(()=>read("bad.json","[1]")),
        msg(()=>objectSource({bucket:"a/b",key:"a.csv"})),
        msg(()=>objectSource({bucket:"valid",key:"a.exe"}))
      ];
    });
    assert(issues.every(Boolean),issues.join(','));
  },credentials);
}).catch(e=>{console.error(e);process.exitCode=1});
