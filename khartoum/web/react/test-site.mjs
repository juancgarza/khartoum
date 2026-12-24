// Exercise the production bytes with a plain file host at two possible mount
// points. Any unexpected request (including calls to a local Vault) fails.
import {chromium} from "playwright-core";
import {createServer} from "vite";
import assert from "node:assert/strict";
import {readFile,mkdtemp,rm} from "node:fs/promises";
import {tmpdir} from "node:os";
import {join} from "node:path";
import {pathToFileURL} from "node:url";

const cloudflare=process.argv.includes("--cloudflare");
const browser=await chromium.launch({executablePath:process.env.CHROME});
const temp=await mkdtemp(join(tmpdir(),"Khartoum site "));
const origin="https://worksheet.invalid";
async function exercise(base,{dev=false,mobile=false,target}={}){
  const context=await browser.newContext({viewport:mobile?{width:390,height:800}:{width:1248,height:800}});
  const page=await context.newPage(),errors=[];
  page.setDefaultTimeout(15000);
  page.on("pageerror",e=>{console.error(e.stack?.slice(0,500));errors.push(e.message)});
  page.on("console",msg=>{if(msg.type()==="error")errors.push(msg.text().slice(0,280))});
  await page.route(/^https?:/,async route=>{
    const url=route.request().url();
    if(target&&url===base)return route.continue();
    if(!target&&url.startsWith(base)){
      if(dev)return route.continue();
      const name=url.slice(base.length)||"index.html";
      if(/^(?:index\.html|assets\/[A-Za-z0-9_-]+\.js)$/.test(name)){
        const body=await readFile(join("dist",name));
        return route.fulfill({body,contentType:name.endsWith(".js")?"text/javascript":"text/html"});
      }
    }
    errors.push(url);await route.abort();
  });
  const ready=()=>page.waitForFunction(()=>window.khartoumReady);
  const press=key=>page.keyboard.press(key);
  const click=name=>page.getByRole("button",{name,exact:true}).last().click();
  const value=addr=>page.locator("#cell-"+addr).innerText();
  const jump=async addr=>{await press("F1");await page.getByLabel("Find command").fill(addr);await press("Enter")};
  try{
    const home=await page.goto(base);
    if(target){
      assert.equal(home.status(),200);
      const csp=home.headers()["content-security-policy"]||"";
      assert.match(csp,/connect-src 'none'/);
      assert.equal(csp.match(/sha256-/g)?.length,3);
      assert.equal(home.headers()["x-content-type-options"],"nosniff");
      assert.equal(home.headers()["referrer-policy"],"no-referrer");
      assert.deepEqual(await home.body(),await readFile("dist-cloudflare/index.html"));
    }
    await ready();
    assert.equal(await page.locator("iframe").count(),0);
    if(!dev)assert.equal(await page.locator("script[src],link[rel=stylesheet]").count(),0);
    assert.equal(await page.locator("#app .theme-switch[data-react]").count(),1);
    assert.equal(await page.evaluate(()=>vaultOrigin),false);
    await page.waitForFunction(()=>document.fonts.status==="loaded");
    if(process.env.SHOTS)await page.screenshot({path:"/tmp/kh-react-"+(mobile?"phone":"desktop")+".png"});
    assert(await page.locator(".command-open svg").isVisible());
    await jump("D2");
    await page.keyboard.type("2500");await press("Enter");
    assert.equal(await value("D10"),"$4,980");
    if(target&&!mobile){
      await page.click("#macro");await page.click("#previewMacro");
      assert.match(await page.textContent("#macroPreview"),/9 changed cells/);
      await page.click("#confirm");
      assert.equal(await page.evaluate(()=>raw(8,1)),"Review");
      await page.click("#undo");
    }
    await click("Horses");assert.equal(await page.inputValue("#address"),"A1");
    await click("Expenses");
    await press("Alt+2");await page.locator(".sql-table tbody tr").first().waitFor();
    await click("Buckets");await page.locator(".studio-offline").waitFor();
    await click("Redis");await page.locator(".studio-offline").waitFor();
    await click("Sheet");await page.locator("#studio").waitFor({state:"detached"});
    if(!mobile){
      await click("Use Paper theme");
      await page.getByRole("button",{name:"Use Blood theme"}).waitFor();
    }
    await page.evaluate(()=>storageState.pending);
    await page.reload();await ready();await jump("D10");
    assert.equal(await value("D10"),"$4,980");
    if(!mobile)assert.equal(await page.locator("html").getAttribute("data-theme"),"paper");
    if(!dev&&!mobile){
      await click("Export");await page.getByText("Portable workbook (.html)…",{exact:true}).click();
      const download=page.waitForEvent("download");await click("Download HTML");
      const file=join(temp,"Reopen.html");
      await (await download).saveAs(file);
      await context.setOffline(true);
      await page.goto(pathToFileURL(file).href);await ready();
      assert(!await page.evaluate(()=>!!window.khartoumUI));
      await jump("D10");
      assert.equal(await value("D10"),"$4,980");
    }
    assert.deepEqual(errors,[]);
    console.log((target?"Cloudflare "+target+" local":dev?"Vite dev":"Production "+base)+" passed"+(mobile?" at phone width":""));
  }catch(error){
    console.error(errors,await page.evaluate(()=>[document.activeElement?.id,document.querySelector('#address')?.value,document.querySelector('#toast')?.textContent]));
    throw error;
  }finally{await context.close()}
}
try{
  if(cloudflare){
    const {withCloudflare}=await import("./test-cloudflare.mjs");
    for(const target of ["Workers","Pages"]){
      await withCloudflare(target,temp,async url=>{
        await exercise(url,{target});
        await exercise(url,{target,mobile:true});
      });
    }
  }else{
    await exercise(origin+"/");
    await exercise(origin+"/budget/khartoum/",{mobile:true});
  }
  if(!cloudflare&&!process.env.STATIC_ONLY){
    const server=await createServer({server:{host:"127.0.0.1",port:0,open:false},logLevel:"error"});
    try{await server.listen();await exercise(server.resolvedUrls.local[0],{dev:true})}
    finally{await server.close()}
  }
}finally{
  await browser.close();await rm(temp,{recursive:true,force:true});
}
