// Exercise the production bytes with a plain file host at two possible mount
// points. Any unexpected request (including calls to a local Vault) fails.
import {chromium} from "playwright-core";
import {exerciseGuides} from "./test-guides.mjs";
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
      assert.match(csp,/worker-src blob:/);
      assert.equal(csp.match(/sha256-/g)?.length,3);
      assert.equal(home.headers()["x-content-type-options"],"nosniff");
      assert.equal(home.headers()["referrer-policy"],"no-referrer");
      // Chromium can evict the document from its inspector cache before
      // page.goto returns. Check the served bytes independently with no
      // redirects, while testing the response headers on the navigation.
      const delivered=await context.request.get(base,{maxRedirects:0});
      assert.equal(delivered.status(),200);
      assert.equal(delivered.headers()["content-security-policy"],csp);
      assert.deepEqual(await delivered.body(),await readFile("dist-cloudflare/index.html"));
      await delivered.dispose();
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
    // Run both file formats in fresh local workers under the actual site's
    // policy. The operator's live edits and undo state stay in the editor.
    const checkBatch=async()=>{
      const result=await page.evaluate(async()=>{
        const files=[new File([excelBytes()],"Expenses.xlsx"),new File([serializeBook()],"Expenses.khartoum")];
        const job={format:"khartoum.recipe/v1",steps:[{tool:"check_cells",
          args:{checks:[{address:"Expenses!D10",expected:4980}]}}]};
        const before=[serializeBook(),undo.length,model.lastCalculation];
        const report=await agentRunFiles(files,job,true,new AbortController().signal,()=>{});
        return {report,unchanged:JSON.stringify(before)===JSON.stringify([serializeBook(),undo.length,model.lastCalculation])};
      });
      assert.equal(result.unchanged,true);
      assert.deepEqual(result.report.totals,{files:2,passed:2,review:0,observed:0,errors:0,verified:2,checked:2,failed:0});
    };
    await checkBatch();
    // The session sees unsaved edits in the current React worksheet. It
    // never registers browser tools or changes the input during replay.
    await jump("Tool session");
    const tools=page.locator(".agent-workbench[open]");
    await tools.getByRole("button",{name:"Start local session"}).click();
    await tools.getByLabel("Tool command").fill("/read_range Expenses!D10");
    await tools.getByRole("button",{name:"Run command"}).click();
    assert.match(await tools.locator(".aw-command-card").innerText(),/4,980/);
    await tools.getByRole("button",{name:"Replay",exact:true}).click();
    // Replay recalculates asynchronously. The empty receipt is present while it runs.
    await tools.locator(".aw-command-receipt").filter({hasText:"Every field matched"}).waitFor();
    await press("Escape");assert.equal(await value("D10"),"$4,980");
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
    // Execute the bundled decoder under the actual worker policy, then
    // recalculate a deliberately stale Excel 2003 XML formula in Blood.
    const importTest=async()=>{
      const result=await page.evaluate(async()=>{
        const xml='<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">'+
          '<Worksheet ss:Name="Week"><Table><Row><Cell><Data ss:Type="Number">17</Data></Cell>'+
          '<Cell ss:Formula="=RC[-1]*3"><Data ss:Type="Number">-1</Data></Cell></Row></Table></Worksheet></Workbook>';
        const imported=await openOfficeFile("Purse.xml",new TextEncoder().encode(xml));
        const tab=imported.sheets[0],m=new BloodWorkbook([tab.name]);
        for(const [x,y,v] of entries(tab))m.setUserInput(0,y+1,x+1,inputText(v));
        m.evaluate();
        return [imported.name,tab.name,tab.rows[0][1],m.getCell(0,1,2).text];
      });
      assert.deepEqual(result,["Purse","Week","=A1*3","51"]);
    };
    await importTest();
    // Exercise worksheet commands and the Blood engine through the React shell.
    // Each example is one undoable change. Return to the user's sheet before
    // exporting it, so the offline file test also verifies the undo boundary.
    await jump("Example gallery");
    const gallery=page.getByRole("dialog",{name:"Example gallery"});
    if(mobile){
      const picker=gallery.getByLabel("Example workbook");
      await picker.selectOption(await picker.locator("option").filter({hasText:/^Weekend /}).getAttribute("value"));
    }else await gallery.getByRole("tab",{name:"Weekend",exact:true}).click();
    await click("Open example");
    assert.equal(await page.inputValue("#address"),"B2:E8");
    await press("Alt+=");
    assert.equal(await value("E8"),"2,540");
    assert.equal(await page.evaluate(()=>valueAt(0,9)),"All totals match");
    await press("Control+z");
    await jump("A1:D7");
    await press("Control+q");
    const analysis=page.getByRole("dialog",{name:"Quick Analysis"});
    await analysis.getByRole("tab",{name:"Totals"}).click();
    assert.deepEqual(await analysis.locator(".quick-values strong").allTextContents(),["790","1,055","695"]);
    await press("Escape");await analysis.waitFor({state:"hidden"});
    await press("Control+z");await jump("D10");
    assert.equal(await value("D10"),"$4,980");
    if(!dev&&!mobile){
      await click("Export");await page.getByText("Portable workbook (.html)…",{exact:true}).click();
      const download=page.waitForEvent("download");await click("Download HTML");
      const file=join(temp,"Reopen.html");
      await (await download).saveAs(file);
      await context.setOffline(true);
      await page.goto(pathToFileURL(file).href);await ready();
      assert(!await page.evaluate(()=>!!window.khartoumUI));
      await importTest();
      await jump("D10");
      assert.equal(await value("D10"),"$4,980");
      await checkBatch();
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
        if(target==="Workers")await exerciseGuides(browser,url,true);
      });
    }
  }else{
    await exercise(origin+"/");
    await exercise(origin+"/budget/khartoum/",{mobile:true});
    await exerciseGuides(browser,origin+"/budget/khartoum/");
  }
  if(!cloudflare&&!process.env.STATIC_ONLY){
    const server=await createServer({server:{host:"127.0.0.1",port:0,open:false},logLevel:"error"});
    try{await server.listen();await exercise(server.resolvedUrls.local[0],{dev:true})}
    finally{await server.close()}
  }
}finally{
  await browser.close();await rm(temp,{recursive:true,force:true});
}
