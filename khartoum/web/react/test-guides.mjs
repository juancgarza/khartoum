// Run against the production app mounted below a subpath, or a real
// Wrangler asset mount. Only this document may be fetched.
import assert from "node:assert/strict";
import {readFile} from "node:fs/promises";

export async function exerciseGuides(browser,base,worker=false){
  const context=await browser.newContext({viewport:{width:1190,height:800}}),errors=[];
  const asset=worker?null:await readFile("dist/index.html");
  const ready=page=>page.waitForFunction(()=>window.khartoumReady);
  context.on("page",page=>page.on("pageerror",e=>errors.push(e.message)));
  await context.route(/^https?:/,async r=>{
    const req=r.request(),url=new URL(req.url());url.search="";
    if(req.method()==="GET"&&req.isNavigationRequest()&&url.href===base)
      return worker?r.continue():r.fulfill({body:asset,contentType:"text/html"});
    errors.push("Unexpected request");return r.abort();
  });
  const open=async(page,query="")=>{
    const response=await page.goto(base+query);
    assert.equal(response.status(),200);
    if(worker)assert.match(response.headers()["content-security-policy"],/connect-src 'none'/);
    await ready(page);
  };
  const capture=page=>page.evaluate(async()=>{await storageState.pending;return [key,book.name,book._id,localStorage.getItem(key)]});
  const inspect=async page=>{
    await page.getByRole("button",{name:"Allow formula access and investigate"}).waitFor();
    assert.equal(await page.locator(".iv-step").count(),0);
    assert.deepEqual(await page.evaluate(()=>[book.name,current().name,$("address").value,model.getCellContent(1,4,4)]),
      ["Intermission","Statement","E5","0"]);
  };
  try{
    const home=await context.newPage();await open(home);
    await home.evaluate(()=>writeCells(()=>set(3,1,"2500")));
    const original=await capture(home);
    assert.equal(original[0],"khartoum.workbook.v1");assert(original[3]);
    await home.click("#file");await home.getByText("Guided examples…",{exact:true}).click();
    const card=home.locator(".walkthroughs[open]"),links=card.locator(".guide-option");
    assert.equal(await links.count(),13);
    const hrefs=await links.evaluateAll(els=>els.map(a=>[a.dataset.guide,a.href,a.target,a.rel]));
    assert.equal(new Set(hrefs.map(([id])=>id)).size,13);
    for(const [id,url,target,rel] of hrefs){
      assert.equal(url,base+"?try="+id);assert.equal(target,"_blank");assert.match(rel,/noopener/);
    }
    await card.getByRole("button",{name:"Fix 5"}).click();
    assert.equal(await card.locator(".guide-option:visible").count(),5);
    await card.getByRole("button",{name:"All 13"}).click();
    const wait=context.waitForEvent("page");
    await card.locator('[data-guide="investigate"]').click();
    const guide=await wait;await ready(guide);await inspect(guide);
    assert.equal(await guide.evaluate(()=>window.opener===null),true);
    const separate=await capture(guide);
    assert.equal(separate[0],original[0]+".guide.investigate");assert.notEqual(separate[2],original[2]);
    await guide.keyboard.press("Escape");
    await guide.evaluate(()=>writeCells(()=>set(7,29,"my rehearsal")));
    const edited=await capture(guide);
    await guide.reload();await ready(guide);
    assert.equal(await guide.evaluate(()=>raw(7,29)),"my rehearsal");
    assert.equal(await guide.locator(".agent-workbench[open]").count(),0);
    await guide.click(".guide-badge");
    const menu=guide.locator(".walkthroughs[open]");
    for(const [width,height] of [[390,800],[320,640],[844,390],[1190,800]]){
      await guide.setViewportSize({width,height});
      const sizes=await menu.evaluate(el=>[el,...el.querySelectorAll("form,.guide-cards,.guide-option")].every(
        n=>n.scrollWidth<=n.clientWidth+1&&(n.matches(".guide-cards")||n.scrollHeight<=n.clientHeight+1)));
      assert(sizes,"Guided examples fit at "+width+"x"+height);
    }
    assert.equal(await menu.locator(".guide-home").getAttribute("href"),base);
    await menu.getByRole("button",{name:"Restart Intermission in a new copy"}).click();await inspect(guide);
    assert.notEqual((await capture(guide))[2],edited[2]);
    assert.equal(await guide.evaluate(async id=>(await savedDocument(id)).data.includes("my rehearsal"),edited[2]),true);
    await guide.close();await home.reload();await ready(home);
    assert.deepEqual(await capture(home),original);
    if(!worker){
      for(const query of ["?try=__proto__","?try=investigate&try=issues","?try=https%3A%2F%2Fexample.org"]){
        await open(home,query);assert.deepEqual(await capture(home),original);
        assert.equal(await home.locator(".guide-badge").count(),0);
      }
      for(const [id] of hrefs){
        if(id==="investigate")continue;
        await open(home,"?try="+id);
        const selector=({history:".kh-history[open]",precision:".calculation-panel[open]",spills:".spill-window"})[id]||".agent-workbench[open]";
        await home.locator(selector).waitFor({timeout:8000});
        assert.deepEqual(await home.evaluate(()=>[currentGuide.id,book.name===currentGuide.name,$("address").value===currentGuide.cell.split("!")[1]]),[id,true,true]);
      }
      assert.equal(await home.evaluate(k=>localStorage.getItem(k),original[0]),original[3]);
    }
    assert.deepEqual(errors,[]);
    console.log("Isolated guide links, permission prompt, restart, responsive layout and original autosave passed");
  }finally{await context.close()}
}
