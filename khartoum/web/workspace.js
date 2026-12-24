"use strict";
function workspaceOrigin(){
  const status=element("button","workspace-origin");
  status.type="button";status.onclick=connections;status.setAttribute("aria-label","Connection details");
  status.title=vaultOrigin?location.host:"SQLite and formulas run on this device";
  status.innerHTML='<svg width="31" height="20" viewBox="0 0 31 20" fill="none" aria-hidden="true" stroke="currentColor" stroke-width="1.6" stroke-linejoin="round"><path d="M0 11h6l2-5 4 12 5-16 3 12 3-6 2 3h6"/></svg>';
  status.append(demoProfile?"Demo Vault":vaultOrigin?"Local Vault":"Offline");
  return status;
}
function sheetCommands(go){
  const actions=workspaceCommands(go);
  const open=(fn)=>()=>{focusGrid();attempt(fn)};
  actions.address=addr=>open(()=>goTo(addr))();
  for(const [label,image,run,note,key] of [
    ...(demoProfile?[["Demo guide","BookOpen",sampleGuide,"Help"]]:[]),
    ["Connection details","Activity",connections,"Local Vault"],
    ["Browse functions","SquareFunction",showFunctions,"Formulas"],
    ["Inspect selected cell","SearchCode",inspectFormula,"Formulas"],
    ["Add formula lab","FlaskConical",formulaLab,"Formulas"],
    ["Chart selected range","ChartColumn",()=>chartDialog(),"Insert"],
    ["Create pivot table","TableProperties",pivotPanel,"Data"],
    ["Save sheet to bucket","CloudUpload",()=>dataStudio("objects",{save:"csv"}),"S3"],
    ["Save workbook to bucket","CloudUpload",()=>dataStudio("objects",{save:"khartoum"}),"S3"],
    ["Query workbook sheets","SquareTerminal",()=>dataStudio("sql",{source:"sheets"}),"SQL"],
    ["Open embedded SQLite","Database",()=>dataStudio("sql",{source:"local"}),"SQL"],
    ...(vaultOrigin?[["Query Vault database","Database",()=>dataStudio("sql",{source:"server"}),"SQL"],
      ["Query Vault catalog","FileStack",()=>dataStudio("sql",{source:"catalog"}),"SQL"]]:[]),
    ["Import selection into SQL","DatabaseZap",()=>dataStudio("sql",{source:"local",importRange:true}),"Data"],
    ["Macros","CodeXml",()=>$("macro").click(),"Blood"],
    ["Find and replace","Search",()=>findCells(true),"Edit","Ctrl H"],
    ["Edit cell link","Link",editLink,"Insert","Ctrl K"],
    ["Add or edit note","StickyNote",editNote,"Insert","⇧ F2"],
    ["New sheet","Plus",()=>$("add").click(),"Insert"],
    ["Freeze above and left of "+ref(a.x,a.y),"Table2",()=>freezePanes(a.x,a.y),"View"],
    ["Unfreeze panes","Table2",()=>freezePanes(0,0),"View"],
    ["Show formulas or results","SquareFunction",toggleFormulaDisplay,"View","Ctrl \u0060"],
    ["Local workbooks","FolderOpen",()=>localLibrary(false),"File"],
    ["Version history","History",()=>localLibrary(true),"File"],
    ["Compare with file","ArrowLeftRight",chooseComparison,"File"],
    ...(vaultOrigin?[["Compare sheet with bucket","ArrowLeftRight",()=>dataStudio("objects",{save:"csv",compare:true}),"S3"]]:[]),
    ["Download workbook","Download",backup,"File","Ctrl S"],
    ["Print or save PDF","Printer",printDialog,"File","Ctrl P"],
    ["Export portable HTML workbook","PackageOpen",portableDialog,"File"],
    ["Export as Excel","FileSpreadsheet",() => download(book.name+".xlsx",excelBytes(),"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),"File"],
    ["Keyboard shortcuts","Keyboard",showShortcuts,"Help","Ctrl /"]
  ])actions.push({label,image,run:open(run),note,key});
  book.sheets.forEach((s,i)=>{if(!s.hidden)actions.push({label:s.name,image:"Sheet",note:"Sheet",run:open(()=>switchTo(i))})});
  for(const q of book.queries||[])actions.push({label:q.name,image:"SquareTerminal",note:"Saved SQL",run:open(()=>dataStudio("sql",{source:q.source,saved:q}))});
  return actions;
}
function studioCommands(go,root){
  const actions=workspaceCommands(go);
  actions.push({label:"Connection details",image:"Activity",note:"Local Vault",run:connections});
  for(const b of root.querySelectorAll("button")){
    if(b.matches(".sql-rail .studio-item")){
      const saved=!!b.closest(".saved-query");
      actions.push({label:b.getAttribute("aria-label"),image:saved?"FileCode":"Table2",
        note:saved?"Saved SQL":"Table or view",hint:b.querySelector("small")?.textContent,run:()=>b.click()});
      continue;
    }
    if(!b.getClientRects().length||b.disabled||b.closest(".sql-table")||b.closest(".studio-item")!==null)continue;
    const label=b.getAttribute("aria-label")||b.title;
    if(!label||/^(?:delete|remove|abort|cancel|close)\b/i.test(label))continue;
    actions.push({label,image:"ArrowRight",note:"Data studio",run:()=>b.click()});
  }
  return actions;
}

function installWorkspace(){
  loadLook();
  window.addEventListener("kh-theme",()=>{
    if(!window.khartoumReady)return;
    const visible=!!cell(a.x,a.y);
    render();
    if(visible)revealCell(a.x,a.y);
  });
  const go=section=>{
    menu.hidden=true;
    if(section==="sheet")focusGrid();
    else dataStudio(section);
  };
  const shell=navigation("sheet",go,()=>sheetCommands(go),workspaceOrigin());
  shell.nav.children[1].id="studioButton";
  $("app").prepend(shell.top);
  if(demoProfile){
    const guide=button("Demo guide","BookOpen",sampleGuide);
    guide.id="demo-guide";guide.title="Try the sample workflow";
    $("publishSheet").before(guide);
  }
  $("publishSheet").hidden=!vaultOrigin;
  $("publishSheet").onclick=()=>dataStudio("objects",{save:"csv"});
  installNavigationKeys();
}

// Presentation only. Preserve explicit foreground/background pairs and keep
// the workbook's stored colors intact for exports and the formatting tools.
function displayColor(fg,bg){
  function dark(hex){
    if(!/^#[0-9a-f]{6}$/i.test(hex))return hex==="black";
    const [r,g,b]=hex.slice(1).match(/../g).map(v=>parseInt(v,16));
    return 0.25*r+0.65*g+0.1*b<133;
  }
  if(bg)return fg||(dark(bg)?"#fff":"#171516");
  if(!fg||document.documentElement.dataset.theme==="paper")return fg;
  return dark(fg)?"color-mix(in srgb, "+fg+" 52%, white)":fg;
}
