const test=require("./harness.cjs");
const {studioTools,withVault}=require("./studio-harness.cjs");
test("Local connections and temporary object links",async context=>{
  const {p,run,assert}=context;
  const {studio,button,modal,byName,fill,submit,shown,label,shot}=studioTools(context);
  await p.waitForFunction(()=>window.khartoumReady);
  await p.getByRole("button",{name:"Connection details"}).click();
  assert.equal(await label("Start Vault",modal).inputValue(),"./launch.sh");
  await submit("Done");
  const credentials={id:"link-test",secret:"disposable-local-signing-secret"};
  const object="stable + río & home.csv";
  await withVault(async url=>{
    const app=new URL(url);
    await p.context().grantPermissions(["clipboard-read","clipboard-write"],{origin:app.origin});
    await p.goto(url+"#objects");await studio.locator(".studio-message.failed").waitFor();
    await button("Connection details");
    await modal.locator(".connection-ready").waitFor();
    assert.equal(await label("Redis · RESP2",modal).inputValue(),"redis-cli -h 127.0.0.1 -p "+app.port);
    assert.equal(await label("SQL · PostgreSQL wire",modal).inputValue(),"psql -X postgresql://local@"+app.host+"/vault");
    assert.equal(await label("S3 · list buckets",modal).inputValue(),"aws --endpoint-url "+app.origin+"/s3 s3 ls");
    await byName(modal,"Copy Redis · RESP2").click();
    assert.equal(await run(()=>navigator.clipboard.readText()),"redis-cli -h 127.0.0.1 -p "+app.port);
    await shot("connections");await submit("Done");
    await button("Local credentials");
    await fill("Local access key",credentials.id);await fill("Local secret key",credentials.secret);await submit("Connect");
    await button("New bucket");await submit("Create bucket");
    const store=text=>run(async({credentials,object,text})=>{
      const res=await s3Call({credentials},"PUT",objectPath("horse-sheets",object),{},text,{},true);
      return res.headers.get("x-amz-version-id");
    },{credentials,object,text});
    const version=await store("type,amount\nhay,100");
    assert(version);
    await button("Refresh buckets");await button(object);await shown(".object-preview");
    async function createLink(fixed){
      await button("Temporary link");
      const pin=label("Pin this version",modal);
      assert(await pin.isChecked());
      if(!fixed)await pin.uncheck();
      await label("Link lifetime",modal).selectOption("60");
      await shot("temporary");
      await byName(modal,"Create link").click();
      const field=label("Local read link",modal);
      const link=await field.inputValue();
      await byName(modal,"Copy Local read link").click();
      assert.equal(await run(()=>navigator.clipboard.readText()),link);
      await submit("Done");
      const parsed=new URL(link);
      assert.equal(parsed.origin,app.origin);
      assert.equal(parsed.searchParams.get("X-Amz-Expires"),"60");
      assert.equal(parsed.searchParams.get("versionId"),fixed?version:null);
      assert(!link.includes(credentials.secret)&&!await run(()=>serializeBook().includes("X-Amz-Signature")));
      return link;
    }
    const old=await createLink(true),latest=await createLink(false);
    const other=await store("type,amount\nhay,150");
    assert.notEqual(version,other);
    for(const [link,expected] of [[old,100],[latest,150]]){
      const response=await p.request.get(link);
      assert.equal(response.status(),200);
      assert.equal(await response.text(),"type,amount\nhay,"+expected);
    }
    assert.equal((await p.request.get(old.split("?")[0])).status(),403);
    console.log("Pinned and current links kept their distinct meanings through an overwrite");
  },credentials);
  await withVault(async url=>{
    await p.goto(url);
    await p.getByRole("button",{name:"Connection details"}).click();
    assert((await label("S3 · list buckets",modal).inputValue()).includes("--no-sign-request"));
    await p.route("**/_vault/health",r=>r.abort());
    await byName(modal,"Check again").click();
    assert.match(await label("Start Vault",modal).inputValue(),new RegExp(new URL(url).port));
    await p.unroute("**/_vault/health");await byName(modal,"Check again").click();
    await modal.locator(".connection-ready").waitFor();
    await p.setViewportSize({width:320,height:640});
    assert(await modal.evaluate(m=>m.scrollWidth<=m.clientWidth));await shot("mobile-connect");
    await submit("Done");
  });
});
