const fs=require("node:fs"),path=require("node:path");
const test=require("../web/harness.cjs");
const {withVault,studioTools}=require("../web/studio-harness.cjs");
const layers=require("./layers.cjs");
test("Review frames from a fresh disposable store",async ctx=>{
  const {p,run,press}=ctx;
  const {studio,button,shown,fill,submit,label}=studioTools(ctx);
  const compact=!!process.env.MOBILE;
  const out=path.join(__dirname,"review");
  fs.mkdirSync(out,{recursive:true});
  async function capture(name,selector="#studio"){
    await run(()=>document.fonts.ready);
    await p.mouse.move(0,0);
    await p.waitForTimeout(120);
    const html=await run(layers,{selector});
    if(compact)name="mobile-"+name;
    fs.writeFileSync(path.join(out,name+".html"),html);
    console.log(name,html.length);
    await p.screenshot({path:'/tmp/blood-source-'+name+'.png'});
    const page=await p.context().newPage();
    await page.setViewportSize(p.viewportSize());
    await page.setContent(html);
    await page.screenshot({path:'/tmp/blood-layers-'+name+'.png'});
    await page.close();
  }
  await withVault(async url=>{
    await p.goto(url);
    await p.waitForFunction(()=>window.khartoumReady);
    if(compact)await assertMobile();
    function assertMobile(){
      return run(()=>{if(document.getElementById("address").value!=="B10")throw Error("Expected a visible selected cell")});
    }
    await capture("sheet","#app");
    await press("Alt+2");await shown(".studio-result-body .sql-table");await capture("sql");
    await run(async()=>{
      const client={};
      for(const name of ["horse-sheets","stable-backups","training-data"])await s3Call(client,"PUT",objectPath(name));
      const path=objectPath("horse-sheets");
      await s3Call(client,"PUT",path,{versioning:""},"<VersioningConfiguration><Status>Enabled</Status></VersioningConfiguration>");
      await s3Call(client,"PUT",path,{notification:""},'<NotificationConfiguration><QueueConfiguration><Id>khartoum</Id><Queue>'+streamArn+'horse-sheets</Queue><Event>s3:ObjectCreated:*</Event><Event>s3:ObjectRemoved:*</Event></QueueConfiguration></NotificationConfiguration>');
      const files={"2025/Expenses.csv":"category,price\nHay,500","receipts/May.csv":"code,price\nHAY,44","Horses.csv":csvFor(1),"Inventory.csv":csvFor(2),"Stable budget.khartoum":serializeBook(),"Training.json":JSON.stringify({events:12}),"Expenses.csv":csvFor(0)};
      function csvFor(n){return book.sheets[n].rows.map(row=>row.join(',')).join('\n')}
      for(const [key,bytes] of Object.entries(files))await s3Call(client,"PUT",objectPath("horse-sheets",key),{},bytes);
      for(const args of [["HSET","horse:khartoum","age","8","stall","01"],["RPUSH","orders:open","hay","oats"],["SET","stock:hay","32"],["ZADD","track:leaders","82","Juniper","78","Atlas"]])await vaultAPI("redis",{args});
    });
    await button("Buckets");await shown(".studio-grid");await capture("objects");
    await button("Redis");if(compact)await button("Show sources");await button("s3:horse-sheets");await shown(".key-detail table");
    await label("Redis command").fill("XLEN s3:horse-sheets");
    await press("Enter");await p.waitForFunction(()=>document.querySelector(".key-log")?.textContent.includes("XLEN"));
    await capture("redis");
  });
},{viewport:{width:process.env.MOBILE?390:1248,height:800},locale:'en-US',timezoneId:'UTC'});
