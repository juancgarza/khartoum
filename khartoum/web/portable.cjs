const path=require("node:path"),os=require("node:os"),fs=require("node:fs");
const {pathToFileURL}=require("node:url");
const test=require("./harness.cjs"),{withVault,studioTools}=require("./studio-harness.cjs");
test("Portable workbooks, isolation and bucket round trip",async ctx=>{
  const {p,run,assert,menu,file,press,openFile}=ctx;
  const {button,modal,byName,submit,label,fill,shot,shown,download}=studioTools(ctx);
  const temp=fs.mkdtempSync(path.join(os.tmpdir(),"khartoum-portable-"));
  const requests=[];
  p.on("request",req=>{if(/^https?:/.test(req.url()))requests.push(req.url())});
  const link=(name,bytes)=>{
    const out=path.join(temp,name);
    fs.writeFileSync(out,bytes);
    return pathToFileURL(out).href;
  };
  const ready=async()=>p.waitForFunction(()=>window.khartoumReady);
  const open=async url=>{await p.goto(url);await ready()};
  const drain=()=>run(()=>storageState.pending);
  const exportHtml=async(strip=false)=>{
    await menu("Export","Portable workbook (.html)…");
    if(strip){
      for(const name of ["Include saved macros","Include saved queries and refresh links"])await label(name,modal).uncheck();
      await modal.getByLabel(/Include embedded SQLite/).uncheck();
      await shot("portable");
    }
    const pending=p.waitForEvent("download");
    await submit("Download HTML");
    return fs.readFileSync(await(await pending).path());
  };
  try{
    await ready();
    const attack="</script><script>window.accidentalScript=true</script> 🐴";
    await run(async text=>{
      await databaseCall("local","tables",{table:"races",mode:"create",columns:["name","points"],types:["TEXT","INTEGER"],rows:[["Eclipse",62],["North",25]]});
      change(()=>{
        book.name="Trotting · Report";
        book.macros=[{name:"Do not auto-run",source:"SET A1 Danger"}];
        book.queries=[{name:"Races",source:"local",sql:"SELECT name, points FROM races"}];
        put(current(),3,1,"2500");put(current(),0,15,text);
        book.sheets[1].hidden=true;
        book.sheets[2].query={source:"server",sql:"SELECT 1",width:1,height:1};
      });
      const mock=document.createElement("p");
      mock.textContent="DRAFT-NEVER-SERIALIZED";document.body.append(mock);
      sessionStorage.setItem("test-secret","TEMPORARY-NEVER-SERIALIZED");
    },attack);
    await drain();
    const original=await run(()=>serializeBook()),rootKey=await run(()=>key);
    const first=await exportHtml();
    const saved=link("Ride.html",first);
    for(const raw of ["DRAFT-NEVER-SERIALIZED","TEMPORARY-NEVER-SERIALIZED","accidentalScript","Do not auto-run"])
      assert(!first.includes(raw));
    await open(saved);
    assert.equal(await run(()=>serializeBook()),original);
    assert.equal(await run(()=>key===undefined?null:window.accidentalScript),undefined);
    assert.equal(await run(()=>valueAt(3,9)),"4980");
    assert.equal(await run(()=>raw(0,15)),attack);
    assert.notEqual(await run(()=>key),rootKey);
    const instance=await run(()=>key);
    assert.deepEqual(await run(async()=>(await databaseCall("local","query",{sql:"SELECT SUM(points) FROM races"})).rows),[[87]]);
    await run(()=>writeCells(()=>set(3,1,"3000")));await drain();
    await p.reload();await ready();assert.equal(await run(()=>valueAt(3,9)),"5480");
    const second=await exportHtml(true);
    assert(Math.abs(first.length-second.length)<15000);
    await open(link("Public.html",second));
    assert.equal(await run(()=>valueAt(3,9)),"5480");
    assert.equal(await run(()=>book.queries||book.database||book.macros||book.sheets[2].query),undefined);
    assert.notEqual(await run(()=>key),instance);
    await open(saved);assert.equal(await run(()=>valueAt(3,9)),"5480");
    await p.click("#file");await p.getByText("Open original snapshot…",{exact:true}).click();await submit("Open copy");
    assert.equal(await run(()=>valueAt(3,9)),"4980");
    await drain();await open(file);
    assert.equal(await run(()=>key),rootKey);
    assert.equal(await run(()=>serializeBook()),original);
    await openFile("snapshot.html",Buffer.concat([second,Buffer.from("<script>window.accidentalScript=true</script>")]));
    await p.waitForFunction(()=>valueAt(3,9)==="5480");
    assert.equal(await run(()=>window.accidentalScript),undefined);
    await openFile("damaged.html",Buffer.from("<html><script>window.accidentalScript=true</script></html>"));
    await p.waitForFunction(()=>document.querySelector("#toast").textContent.includes("Choose a portable"));
    assert.equal(await run(()=>valueAt(3,9)),"5480");
    assert.deepEqual(requests,[]);
    console.log("Independent library, handoff and re-export, scripts stay inert, no network requests");
    const keys={id:"sign-portal",secret:"secret-only-used-for-local-storage-test"};
    await withVault(async url=>{
      await open(url+"#objects");
      await p.locator(".studio-message.failed").waitFor();await button("Local credentials");
      await fill("Local access key",keys.id);await fill("Local secret key",keys.secret);await submit("Connect");
      await button("New bucket");await submit("Create bucket");
      await button("Save workbook");await label("File format",modal).selectOption("html");
      assert.equal(await label("Object key",modal).inputValue(),"Stable budget.html");
      await submit("Save object");
      await button("Stable budget.html");await shown(".object-info");
      const stored=await download("Download");
      assert(!stored.includes(keys.id)&&!stored.includes(keys.secret));
      const initial=await run(()=>book._id);
      await button("Open");await submit("Open");
      await p.waitForFunction(id=>book._id!==id,initial);
      assert.equal(await run(()=>current().name),"Expenses");
      await open(link("Stored.html",stored));
      assert.equal(await run(()=>valueAt(3,9)),"4280");
      assert.equal(await run(()=>vaultOrigin),false);
      console.log("Stored signed copy contains neither access nor secret key, opened from Vault and directly as a file");
    },keys);
  }finally{fs.rmSync(temp,{recursive:true,force:true})}
});
