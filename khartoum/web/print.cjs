const test=require("./harness.cjs");
const {execFileSync,spawnSync}=require("node:child_process");
const fs=require("node:fs");
const hasPdf=spawnSync("pdftotext",["-v"]).status===0;
test("Print preview, pagination and PDFs",async({p,run,press,go,menu,assert})=>{
  const ui=p.getByRole("dialog",{name:"Print preview"});
  const button=name=>ui.getByRole("button",{name,exact:true}).click();
  const input=name=>ui.getByLabel(name,{exact:true});
  const shot=async name=>{if(process.env.SHOTS)await p.screenshot({path:"/tmp/kh-print-"+name+".png"})};
  const print=async(name,count)=>{
    const bytes=await p.pdf({preferCSSPageSize:true,printBackground:true});
    if(process.env.SHOTS)fs.writeFileSync("/tmp/kh-print-"+name+".pdf",bytes);
    assert.equal(bytes.subarray(0,5).toString(),"%PDF-");
    await p.waitForFunction(()=>!document.querySelector("#printout"));
    assert.equal(await run(()=>document.querySelectorAll("#paper-rules").length),0);
    if(!hasPdf)return [];
    const out=execFileSync("pdftotext",["-layout","-","-"],{input:bytes}).toString();
    const pages=out.split("\f").filter(str=>str.length);
    assert.equal(pages.length,count,"PDF page count for "+name+" was "+pages.length);
    assert(pages.every(t=>t.trim()),name+" produced blank pages");
    return pages;
  };
  await p.waitForFunction(()=>window.khartoumReady);
  const saved=await run(()=>serializeBook());
  await press("Control+p");await ui.waitFor();
  assert.equal(await ui.locator(".print-problem").textContent(),"");
  assert.equal(await ui.locator(".page-counter").textContent(),"1 / 1");
  assert.equal(await ui.locator(".paper-page .plot-svg").count(),2);
  assert(await ui.locator(".paper-page").evaluate(page=>{
    const [left,right]=[...page.querySelectorAll(".plot-svg")].map(svg=>svg.getBoundingClientRect());
    const box=page.getBoundingClientRect();
    return left.right<right.left&&right.right<box.right&&right.bottom<box.bottom;
  }));
  await shot("budget");
  const budget=await print("budget",1);
  if(hasPdf){
    assert.match(budget[0],/Expense breakdown/);assert.match(budget[0],/29,535/);
    assert.match(budget[0],/4,280/);assert(!budget[0].includes("Save page setup"));
  }
  await input("Print area").selectOption("all");
  assert.equal(await ui.locator(".page-counter").textContent(),"1 / 3");
  await button("Next page");assert.match(await ui.locator(".paper-page").innerText(),/Khartoum/);
  await press("PageDown");assert.match(await ui.locator(".paper-page").innerText(),/Hay bales/);
  const all=await print("all",3);
  if(hasPdf){
    assert.match(all[1],/Juniper/);assert.match(all[2],/Saddle pads/);assert.doesNotMatch(all[2],/Juniper/);
  }
  await press("Escape");await ui.waitFor({state:"detached"});
  assert.equal(await run(()=>serializeBook()),saved);
  assert.equal(await p.inputValue("#address"),"D10");assert.equal(await run(()=>valueAt(3,9)),"4280");
  await go("B2:D5");await menu("Export","Print / PDF…");
  await input("Print area").selectOption("selection");await input("Orientation").selectOption("portrait");
  await input("Paper size").selectOption("Letter");await input("Gridlines").check();await input("Row and column labels").check();
  assert.equal(await ui.locator(".paper-page .paper-cell").count(),12);
  assert.equal(await ui.locator(".paper-page .plot-svg").count(),0);
  const selected=await print("selection",1);
  if(hasPdf){
    assert.match(selected[0],/1,800/);assert.doesNotMatch(selected[0],/Boarding|29,535/);
  }
  await button("Save page setup");
  assert.match(await ui.locator(".print-summary").textContent(),/Saved for Expenses/);
  await button("Close print preview");await ui.waitFor({state:"detached"});
  const prefs=await run(()=>{
    const text=Codec.strFromU8(Codec.unzipSync(excelBytes())["xl/worksheets/sheet1.xml"]);
    const setup=asXml(text);
    const attr=tag=>Object.fromEntries([...setup.querySelector(tag).attributes].map(a=>[a.name,a.value]));
    return {saved:current().print,page:attr("pageSetup"),print:attr("printOptions")};
  });
  assert.equal(prefs.saved.paper,"Letter");
  assert.equal(prefs.page.orientation,"portrait");assert.equal(prefs.page.paperSize,"1");
  assert.equal(prefs.print.gridLines,"1");assert.equal(prefs.print.headings,"1");
  await press("Control+z");assert.equal(await run(()=>current().print),undefined);
  await run(()=>{
    const rows=[["Part","Notes","Quantity"],...seq(120).map(i=>["Item "+(i+1),i===2?"wrapped\nsecond line":"Part description",String(15+i)])];
    const s=sheet("Long report",rows);
    s.hiddenRows=[5];s.hiddenCols=[2];
    s.heights={3:45};s.styles.B4={wrap:true};s.merges=[[0,36,1,37]];
    put(s,1,36,"");put(s,1,37,"");put(s,0,37,"");
    s.filters=[{x:2,include:rows.slice(1).map(row=>row[2]).filter(v=>v!=="21")}];
    s.validations=[{kind:"checkbox",range:[1,45,1,45]}];put(s,1,45,"TRUE");
    const other=sheet("Private",[["Not in output"]]);other.hidden=true;
    loadBook({name:"Warehouse",sheets:[s,other],index:0});
  });
  await p.click("#file");await p.getByText("Print / PDF…",{exact:true}).click();
  await input("Print area").selectOption("all");await input("Gridlines").check();
  const pages=await run(()=>printPreview.plan.pages.length);
  assert(pages>=3);
  const details=await run(()=>{
    const plan=printPreview.plan;
    return plan.pages.map((part,index)=>({
      ids:part.y.ids,controls:renderPaper(plan,index).querySelectorAll("input,button").length
    }));
  });
  for(const {ids,controls} of details){
    assert.equal(controls,0);assert.equal(ids[0],0);
    assert(!ids.includes(5)&&!ids.includes(7));
    if(ids.includes(36))assert(ids.includes(37));
  }
  const report=await print("report",pages);
  if(hasPdf){
    assert(report.every(t=>t.includes("Part")&&t.includes("Notes")&&!t.includes("Quantity")&&!t.includes("Not in output")));
    assert.match(report[0],/second line/);assert.match(report.at(-1),/Item 120/);
    assert.doesNotMatch(report.join(""),/\bItem (5|7)\b/);
  }
  await p.setViewportSize({width:390,height:830});await shot("mobile");
  await button("Close print preview");await ui.waitFor({state:"detached"});
  await run(()=>loadBook({name:"Sparse",sheets:[sheet("Data")],index:0}));
  await run(()=>writeCells(()=>set(16383,1048575,"Far away")));
  await go("XFD1048576");await press("Control+p");
  assert.match(await ui.locator(".print-problem").textContent(),/smaller area/);
  await input("Print area").selectOption("selection");
  assert.match(await ui.locator(".paper-page").innerText(),/Far away/);
  await button("Close print preview");await ui.waitFor({state:"detached"});
  console.log("A4 and Letter, visibility, repeated headings, offscreen ranges and Excel page settings. PDF contents "+(hasPdf?"verified":"not tested, install pdftotext"));
});
