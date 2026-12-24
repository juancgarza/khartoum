const test=require("./harness.cjs"),{withVault,studioTools}=require("./studio-harness.cjs");
const {gzipSync}=require("node:zlib");
test("S3 Select on signed compressed objects",async ctx=>{
  const {p,assert,run}=ctx;
  const {studio,button,modal,submit,label,fill,shown,results,shot,choose}=studioTools(ctx);
  const keys={id:"select-test",secret:"only-for-a-disposable-vault"};
  const login=async()=>{
    await fill("Local access key",keys.id);await fill("Local secret key",keys.secret);await submit("Connect");
  };
  const name="stats & café.csv.gz";
  await withVault(async url=>{
    const requests=[];
    p.on("request",req=>{
      const u=new URL(req.url());
      if(decodeURIComponent(u.pathname).endsWith(name))requests.push(req);
    });
    await p.goto(url+"#objects");
    await studio.locator(".studio-message.failed").waitFor();
    await button("Local credentials");await login();
    await button("New bucket");await submit("Create bucket");
    const put=async(name,text)=>{
      await choose("Upload files",name,gzipSync(text));await submit("Upload");
    };
    await put(name,'Horse;Age;Tag\nKhartoum;8;"night\nride"\nAtlas;10;lead\nJuniper;6;foal\n');
    await button(name);await button("Query file");
    const remote=label("Run S3 Select in Vault",modal);
    assert(await remote.isChecked());assert(await remote.isDisabled());
    assert(!await label("Include workbook sheets for joins",modal).isVisible());
    await label("Field separator",modal).selectOption(";");
    await shot("select-gzip");
    await submit("Open SQL");
    assert.deepEqual((await results())[0],["Khartoum","8","night\nride"]);
    assert.match(await studio.locator(".studio-message").textContent(),/S3 Select .*scanned .*returned/);
    assert.equal(requests.filter(r=>r.method()==="GET").length,0);
    assert(requests.some(r=>r.method()==="POST"&&r.url().includes("select=")&&r.headers().authorization));
    await button("File summary");assert.deepEqual(await results(),[["3"]]);
    const sql=label("SQL statement");
    const select=async text=>{await sql.fill(text);await button("Run query");return results()};
    assert.deepEqual(await select('SELECT Horse AS runner, Age AS years FROM S3Object WHERE 0'),[["No matching rows"]]);
    assert.deepEqual(await studio.locator(".sql-table th").allTextContents(),["runner","years"]);
    const statement="SELECT Horse, CAST(Age AS INTEGER) AS Age\nFROM S3Object\nWHERE CAST(Age AS INTEGER) >= @{Horses!B2}\nORDER BY Age DESC";
    assert.deepEqual(await select(statement),[["Atlas","10"],["Khartoum","8"]]);
    const req=requests.at(-1).postData();
    assert(req.includes("<VaultParameters>[8]</VaultParameters>")&&req.includes("&gt;= ?"),req);
    await shot("select-stats");
    await button("Save query");await fill("Query name","Veterans");await submit("Save query");
    await button("Link to sheet");
    await p.waitForFunction(()=>current().query?.dataset?.select);
    const saved=await run(()=>serializeBook());
    assert(!saved.includes(keys.secret)&&!saved.includes(keys.id));
    assert.deepEqual(JSON.parse(saved).queries[0].dataset.select,{delimiter:";",header:"USE"});
    await run(str=>{loadBook(JSON.parse(str));change(()=>put(book.sheets.find(s=>s.name==="Horses"),1,1,"10"))},saved);
    await p.click("#refreshLink");await login();
    assert.deepEqual(await run(()=>[valueAt(0,1),valueAt(0,2)]),["Atlas",""]);
    await run(()=>dataStudio("objects"));await studio.locator(".studio-message.failed").waitFor();
    await button("Local credentials");await login();
    const lines="sales.ndjson.gz";
    const json='{"label":"café","invoice":9007199254740993,"amount":1.625}\n{"label":"Shop","amount":null}\n';
    await put(lines,json);
    await button(lines);await button("Query file");
    assert(!await label("First row",modal).isVisible());await submit("Open SQL");
    assert.deepEqual(await results(),[["café","9007199254740993","1.625"],["Shop","NULL","NULL"]]);
    const tested=await run(async({credentials,key})=>{
      const source=objectSource({bucket:"horse-sheets",key,select:{}});
      const request=selectRequest(source,{sql:"SELECT label FROM S3Object"});
      const reply=await s3Call({credentials},"POST",objectPath(source.bucket,key),{select:"","select-type":"2"},request,{"Content-Type":"application/xml"},true);
      const bytes=new Uint8Array(await reply.arrayBuffer());
      function decode(data){
        const stream=new ReadableStream({start(c){
          for(const b of data)c.enqueue(Uint8Array.of(b));
          c.close();
        }});
        return selectEvents(new Response(stream,{headers:reply.headers}));
      }
      const original=await decode(bytes);
      const bad=[bytes.slice(0,-1),bytes.slice(1),bytes.slice(),bytes.slice(),new Uint8Array([...bytes,0])];
      bad[2][1]^=1;bad[3][24]^=1;
      return {rows:original.rows,errors:await Promise.all(bad.map(b=>decode(b).then(()=>"",e=>e.message)))};
    },{credentials:keys,key:lines});
    assert.deepEqual(tested.rows,[["café"],["Shop"]]);
    assert(tested.errors.every(e=>/damaged/.test(e)));
    console.log("Kept 64-bit IDs, NULLs and empty-result headings. Rejected truncated, damaged and trailing data");
    await button("Buckets");
    const v=await run(async credentials=>{
      let id;
      for(const val of [11,12]){
        const response=await s3Call({credentials},"PUT",objectPath("horse-sheets","orders.tsv"),{},"Product\tSales\nApples\t"+val+"\n",{},true);
        if(!id)id=response.headers.get("x-amz-version-id");
      }
      return id;
    },keys);
    await button("Refresh buckets");await button("History of orders.tsv");
    await studio.getByRole("button",{name:"orders.tsv",exact:true}).last().click();
    await button("Query file");assert(!await remote.isChecked());await remote.check();
    await label("First row",modal).selectOption("IGNORE");await submit("Open SQL");
    assert.deepEqual(await results(),[["Apples","11"]]);
    assert.deepEqual(await studio.locator(".sql-table th").allTextContents(),["_1","_2"]);
    await button("Link to sheet");await p.waitForFunction(()=>current().query?.dataset?.version);
    assert.equal(await run(()=>current().query.dataset.version),v);
    await p.click("#refreshLink");await login();assert.equal(await run(()=>valueAt(1,1)),"11");
  },keys);
});
