// Smoke test the actual bundle, on a file origin with networking disabled.
const {unzipSync}=require("fflate");
const {chromium}=require("playwright-core");
const assert=require("node:assert/strict"),path=require("node:path"),fs=require("node:fs");
const {pathToFileURL}=require("node:url");
const os=require("node:os"),crypto=require("node:crypto");

(async()=>{
  const zip=process.argv[2]||path.resolve(__dirname,"../../release/Khartoum-offline.zip");
  const files=unzipSync(fs.readFileSync(zip));
  const data=name=>Buffer.from(files["Khartoum-offline/"+name]);
  for(const line of data("SHA256SUMS").toString().trimEnd().split("\n")){
    const [checksum,name]=line.split("  ");
    assert.equal(crypto.createHash("sha256").update(data(name)).digest("hex"),checksum,name);
  }
  const root=fs.mkdtempSync(path.join(os.tmpdir(),"Khartoum offline "));
  const b=await chromium.launch({executablePath:process.env.CHROME});
  try{
    const ctx=await b.newContext({offline:true,viewport:{width:1180,height:780}});
    const p=await ctx.newPage(),errors=[],remote=[];
    p.on("request",req=>{if(/^https?:/.test(req.url()))remote.push(req.url())});
    p.on("pageerror",error=>errors.push(error.message));
    const visit=async file=>{
      const location=path.join(root,file);
      fs.writeFileSync(location,data(file));
      await p.goto(pathToFileURL(location).href,{timeout:45000});
    };
    await visit("Khartoum.html");
    await p.waitForFunction(()=>window.khartoumReady);
    await p.fill("#address","D2");await p.keyboard.press("Enter");
    await p.keyboard.type("2500");await p.keyboard.press("Enter");
    assert.equal(await p.evaluate(()=>valueAt(3,9)),"4980");
    await p.click("#file");await p.getByText("Open workbook…",{exact:true}).click();
    await p.setInputFiles("#upload",{name:"Formula-lab.khartoum",mimeType:"application/json",buffer:data("examples/Formula-lab.khartoum")});
    await p.waitForFunction(()=>current().name==="Formula lab");
    assert.equal(await p.evaluate(()=>valueAt(5,26)),"29535");
    await p.keyboard.press("Alt+2");
    await p.locator("#studio .sql-table").waitFor();
    assert(await p.locator("#studio .sql-table tbody tr").count()>0);
    await visit("Design-sandbox.html");
    await p.locator('[data-cell="D10"]').waitFor();
    assert.equal(await p.locator('[data-cell="D10"]').innerText(),"$4,280");
    assert.deepEqual(remote,[]);assert.deepEqual(errors,[]);
    console.log("Offline ZIP verified. Workbook formulas, embedded SQL, sample data and sandbox ran with zero network requests.");
  }finally{
    await b.close();fs.rmSync(root,{recursive:true,force:true});
  }
})().catch(e=>{console.error(e);process.exitCode=1});
