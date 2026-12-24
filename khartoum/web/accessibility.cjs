// Test keyboard behavior as well as the names and roles Chromium exposes.
// axe is a developer dependency. No part of it ships in the HTML workbook.
const test=require("./harness.cjs"),{withVault}=require("./studio-harness.cjs");
const {pathToFileURL}=require("node:url"),path=require("node:path");

test("Keyboard and accessibility checks",async({p,run,press,assert,go})=>{
  const failures=[],checked=[];
  async function audit(where){
    await p.evaluate(()=>document.fonts.ready);
    if(!await run(()=>!!window.axe))await p.addScriptTag({path:require.resolve("axe-core/axe.min.js")});
    const issues=await run(async()=>{
      const tags=["wcag2a","wcag2aa","wcag21a","wcag21aa","best-practice"];
      const {violations}=await axe.run({runOnly:{type:"tag",values:tags},resultTypes:["violations"]});
      return violations.map(({id,nodes})=>[id,nodes[0].target,nodes[0].failureSummary]);
    });
    checked.push(where);
    if(issues.length)failures.push([where,issues]);
  }
  async function focusIs(selector){
    assert(await run(s=>!!document.activeElement.closest(s),selector),"Expected keyboard focus in "+selector);
  }
  async function active(address,value){
    const grid=p.getByRole("grid",{name:"Expenses worksheet"});
    await focusIs('[role="grid"]');
    assert.equal(await grid.getAttribute("aria-activedescendant"),"cell-"+address);
    const name=address+" "+value;
    const cell=grid.getByRole("gridcell",{name,selected:true,exact:true});
    assert.equal(await cell.count(),1,"Selected cell should be announced as "+name);
    assert.match(await cell.ariaSnapshot(),/gridcell.*selected/);
  }
  async function keyboard(){
    await active("D10","$4,280");
    await press("Tab");await active("E10","$5,475");
    await press("Shift+Tab");await active("D10","$4,280");
    await press("F6");await focusIs("#tabs .on");
    await press("F6");await focusIs(".workspace-nav .on");
    await press("Shift+F6");await focusIs("#tabs .on");
    await press("Shift+F6");await active("D10","$4,280");
    await press("Shift+F6");await focusIs("#address");
    await press("F6");await active("D10","$4,280");
    await press("ArrowUp");await active("D9","$210");
    await press("ArrowDown");
  }
  const click=name=>p.getByRole("button",{name,exact:true}).last().click();
  await withVault(async url=>{
    await p.goto(url);await p.waitForFunction(()=>window.khartoumReady);
    await keyboard();
    await go("XFD1048576");await active("XFD1048576","blank");
    await press("F6");await focusIs("#tabs .on");await press("Shift+F6");await active("XFD1048576","blank");
    await go("D2");await press("F2");await focusIs("#editor");
    await p.fill("#editor","2500");await press("Enter");await go("D10");
    await active("D10","$4,980");await press("Control+z");await go("D10");await active("D10","$4,280");
    await audit("Sheet");await press("F1");await audit("Commands");await press("Escape");
    for(const id of ["macro","fx","publishSheet"]){
      await p.click("#"+id);
      const front=p.locator("dialog[open]:not(.data-studio)").last();
      await front.waitFor();await audit(id);
      await press("Escape");await front.waitFor({state:"detached"});
      if(id==="publishSheet"){
        await press("Alt+1");await p.locator("#studio").waitFor({state:"detached"});
      }
    }
    await press("Alt+2");await p.locator(".sql-table").waitFor();await audit("SQL");
    await press("Alt+3");await p.locator(".studio-grid").waitFor();await audit("Buckets");
    await press("Alt+4");await p.locator(".key-detail table").waitFor();await audit("Redis");
    await click("Consumer groups");await p.locator(".stream-groups").waitFor();
    await audit("Groups");await press("Escape");
    await click("Khartoum appearance");await audit("Appearance");await press("Escape");
    await click("Use Paper theme");await audit("Paper Redis");
    await press("Alt+2");await p.locator(".sql-table").waitFor();await audit("Paper SQL");
    await press("Alt+1");await p.locator("#studio").waitFor({state:"detached"});await audit("Paper sheet");
  },null,true);
  await p.goto(pathToFileURL(path.resolve(__dirname,"../design/review/play.html")).href);
  await p.locator("#cell-D10").click();await keyboard();await audit("Sandbox");
  for(const name of ["SQL","Buckets","Redis"]){await click(name);await audit("Sandbox "+name)}
  assert.deepEqual(failures,[]);
  console.log("Keyboard traversal, virtual cell focus and "+checked.length+" automated accessibility checks passed");
});
