// Smoke test the actual bundle, on a file origin with networking disabled.
const {unzipSync}=require("fflate");
const {chromium}=require("playwright-core");
const assert=require("node:assert/strict"),path=require("node:path"),fs=require("node:fs");
const {pathToFileURL}=require("node:url");
const os=require("node:os"),crypto=require("node:crypto");

(async()=>{
  const zip=process.argv[2]||path.resolve(__dirname,"../../release/Khartoum-offline.zip");
  const files=unzipSync(fs.readFileSync(zip));
  const prefix="Khartoum-offline/",members=Object.keys(files).map(name=>{
    assert(name.startsWith(prefix));return name.slice(prefix.length);
  });
  const data=name=>{assert(members.includes(name),"Missing in offline ZIP: "+name);return Buffer.from(files[prefix+name])};
  const checked=["SHA256SUMS"];
  for(const line of data("SHA256SUMS").toString().trimEnd().split("\n")){
    const [checksum,name]=line.split("  ");
    checked.push(name);
    assert.equal(crypto.createHash("sha256").update(data(name)).digest("hex"),checksum,name);
  }
  assert.deepEqual(checked.sort(),members.sort());
  let links=0;
  for(const doc of ["CHANGELOG.md","docs/excel.md","docs/agent.md","docs/compatibility.md","docs/analysis.md","docs/forecasting.md","docs/formula-language.md","licenses/blood-dependencies.md"]){
    const content=data(doc).toString().replace(/^```[^\n]*\n[\s\S]*?^```[ \t]*$/gm,"");
    assert(!content.includes("<!-- source checkout -->"));
    for(const match of content.matchAll(/\]\(([^)]*)\)/g)){
      if(/https?:\/\//.test(match[1]))continue;
      const [name,fragment]=match[1].split("#");
      const target=name?path.posix.join(path.posix.dirname(doc),name):doc;
      assert(members.includes(target),doc+" links to "+target);
      if(fragment){
        const headings=[...data(target).toString().matchAll(/^#+ (.*)$/gm)]
          .map(m=>m[1].toLowerCase().replace(/[^\p{L}\p{N}_ -]/gu,"").replaceAll(" ","-"));
        assert(headings.includes(fragment),target+" has no heading "+fragment);
      }
      links++;
    }
  }
  console.log("Checked",links,"local guide links.");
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
    await visit("Compatibility.html");
    await p.locator("#rate span").waitFor();
    assert.equal(await p.locator("#views a").count(),5);
    await p.locator("#function").fill("BESSELI");
    assert.equal(await p.locator("#function-name").textContent(),"BESSELI");
    assert(await p.locator("#reasons p").count()>0);
    await p.locator("#function").fill("JOIN");
    assert.match(await p.locator("#function-match").textContent(),/No GRID case/);
    for(const ext of ["xlsx","khartoum"]){
      const file="examples/Compatibility."+ext;
      assert(members.includes(file));
      assert.equal(await p.locator('a[href="'+file+'"][download]').count(),1);
    }
    const reportBuild=await p.locator("footer code").first().textContent();
    // The historical clock exercise must start away from its target date.
    await p.clock.setFixedTime(new Date("2026-12-28T12:00:00Z"));
    await visit("Khartoum.html");
    await p.waitForFunction(()=>window.khartoumReady);
    await p.fill("#address","D2");await p.keyboard.press("Enter");
    await p.keyboard.type("2500");await p.keyboard.press("Enter");
    assert.equal(await p.evaluate(()=>valueAt(3,9)),"4980");
    await p.click("#file");await p.getByText("Open workbook…",{exact:true}).click();
    await p.setInputFiles("#upload",{name:"Formula-lab.khartoum",mimeType:"application/json",buffer:data("examples/Formula-lab.khartoum")});
    await p.waitForFunction(()=>current().name==="Formula lab");
    assert.equal(await p.evaluate(()=>valueAt(5,26)),"29535");
    const samples=members.filter(name=>/\.(xlsx|khartoum)$/i.test(name));
    assert(samples.includes("examples/Matinee.xlsx")&&samples.includes("examples/Matinee.khartoum"));
    assert(samples.includes("examples/Weekend.xlsx")&&samples.includes("examples/Playbill.khartoum"));
    const digest=crypto.createHash("sha256").update(data("Khartoum.html")).digest("hex");
    assert(samples.includes("examples/Compatibility.xlsx")&&samples.includes("examples/Compatibility.khartoum"));
    assert.equal(reportBuild,digest.slice(0,12));
    // Some guide files deliberately reproduce an issue. Check the exact
    // error counts and stale caches, including zero for their reviewed copies.
    const staticFiles=new Set(["Formula-lab-values","Tack-Room-values","Matinee-Changes","Continuity-Report",
      "Premiere-Report","Turnstile-Report","Turnstile-Checks","Encore-Range","Penny-Checks","monthly/May","monthly/June"]
      .map(s=>"examples/"+s+".xlsx"));
    const issues={Intermission:{"#DIV/0!":13},Standby:{"#SPILL!":4},Marquee:{"#REF!":24}};
    const changed={"Premiere.xlsx":26,"Marquee.xlsx":29,"Encore-Archive.xlsx":5};
    for(const name of staticFiles)assert(samples.includes(name),name);
    let formulas=0;
    for(const name of samples){
      const summary=await p.evaluate(async({file,b64})=>{
        const bytes=fromBase64(b64),excel=file.endsWith(".xlsx");
        const next=excel?await openOfficeFile(file,bytes):JSON.parse(new TextDecoder().decode(bytes));
        loadBook(next);
        const report=importChecks.get(book);
        let formulas=0;const errorTypes={};
        for(const tab of model.inputs)for(const raw of tab.values())if(raw.startsWith("="))formulas++;
        for(const tab of model.results)for(const cell of tab.cells.values())if(cell.type===16)errorTypes[cell.text]=(errorTypes[cell.text]||0)+1;
        return {tabs:book.sheets.length,formulas,errorTypes,changes:report?.changes||0};
      },{file:path.basename(name),b64:data(name).toString("base64")});
      assert(summary.tabs>0,name);
      assert.equal(summary.formulas>0,!staticFiles.has(name),name+" formula status");
      const file=path.basename(name);
      assert.deepEqual(summary.errorTypes,issues[file.split(".")[0]]||{},name+" errors");
      assert.equal(summary.changes,changed[file]||0,name+" changes after Excel import");
      if(name.startsWith("examples/Compatibility.")){
        assert.equal(summary.tabs,12);
        const source=await p.evaluate(()=>model.getCell(book.sheets.findIndex(t=>t.name==="Readme"),15,2).text);
        assert.equal(source,digest,"Scorecard refers to another release");
        assert.equal(await p.evaluate(()=>valueAt(1,3)),"400");
      }
      formulas+=summary.formulas;
    }
    console.log("Opened",samples.length,"offline sample workbooks with",formulas,"live formulas.");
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
