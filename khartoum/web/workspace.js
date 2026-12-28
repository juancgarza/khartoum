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
  actions.r1c1=book.r1c1;
  actions.address=addr=>open(()=>goToInput(addr))();
  for(const [label,image,run,note,key] of [
    ...(demoProfile?[["Demo guide","BookOpen",sampleGuide,"Help"]]:[]),
    ["Connection details","Activity",connections,"Local Vault"],
    [book.r1c1?'Use A1 references':'Use R1C1 references','Grid2X2',toggleR1C1,'View'],
    ["Go To","Crosshair",goToDialog,"Edit","Ctrl G"],
    ["Custom views","Eye",customViewsDialog,"View"],
    ["Navigation pane · Sheets and objects","ListTree",openNavigation,"View"],
    ["Status bar","Sigma",statusPanel,"View"],
    [current().pageBreakPreview?"Normal view":"Page break preview","SquareDashedBottom",toggleBreakPreview,"View"],
    ["Set print area","SquareDashed",()=>editPrintAreas("set"),"View"],
    ["Add to print area","Grid2X2Plus",()=>editPrintAreas("add"),"View"],
    ["Clear print area","Trash2",()=>editPrintAreas("clear"),"View"],
    ["Insert page break","Plus",()=>editCellBreak("add"),"View"],
    ["Remove page break","Minus",()=>editCellBreak("remove"),"View"],
    ["Reset all page breaks","RotateCcw",()=>editCellBreak("reset"),"View"],
    ...(book.customViews||[]).map(v=>["Show view · "+v.name,"Eye",()=>showCustomView(v.id),"View"]),
    ["Insert cells","Grid2X2",()=>shiftCellDialog(false),"Insert","Ctrl +"],
    ["Delete cells","Trash2",()=>shiftCellDialog(true),"Insert","Ctrl −"],
    ["Go To Special","ListChecks",specialDialog,"Edit"],
    ["Select visible cells","Eye",()=>selectSpecial("visible"),"Edit","Alt ;"],
    ["Name Manager","Tags",manageNames,"Formulas","Ctrl F3"],
    ["Create names from selection","ListChecks",createSelectionNames,"Formulas","Ctrl Shift F3"],
    ["Paste name or list","ClipboardList",()=>pasteNameDialog(),"Formulas","F3"],
    ["Define name","Tags",()=>editDefinedName(null,false),"Formulas"],
    ["Browse functions","SquareFunction",showFunctions,"Formulas"],
    ["Formula language","Type",()=>formulaLanguagePanel(),"Formulas"],
    ["Compatibility version · Excel","Type",()=>compatibilityVersionPanel(),"Formulas"],
    ["Function Arguments","SquareFunction",()=>guidedFunction(),"Formulas","Shift F3"],
    ["Inspect selected cell","SearchCode",inspectFormula,"Formulas"],
    ["Worksheet relationships · Map formula links between sheets","Link2",worksheetRelationships,"Formulas"],
    ["Trace precedents","ArrowLeft",()=>traceCell("precedents"),"Formulas"],
    ["Trace dependents","ArrowRight",()=>traceCell("dependents"),"Formulas"],
    ...groupingOptions().map(([label,run,icon])=>[label.replace(/…$/,''),icon,run,'Sheet']),
    ["Fill series","ListOrdered",seriesDialog,"Edit"],
    ["Fill up","ArrowUp",()=>fillDirection("up"),"Edit"],
    ["Fill left","ArrowLeft",()=>fillDirection("left"),"Edit"],
    ["Flash Fill","Zap",flashDialog,"Data","Ctrl E"],
    ["Paste Special","ClipboardList",pasteDialog,"Edit","Ctrl Alt V"],
    ["Inspect spill · Select obstructing cells","Grid2X2",inspectSpill,"Formulas"],
    ["Error checking","ListChecks",errorChecking,"Formulas"],
    ["Trace error","CircleAlert",()=>traceCell("error"),"Formulas"],
    ["Remove arrows","X",clearArrows,"Formulas"],
    ["Watch window","Eye",watchWindow,"Formulas"],
    ["Watch selection","BookmarkPlus",watchSelection,"Formulas"],
    ["Explain formula","BookOpenText",()=>openExplanation(),"Formulas"],
    ["Evaluate formula","Play",()=>evaluationPanel(),"Formulas"],
    ["Add formula lab","FlaskConical",formulaLab,"Formulas"],
    ["Example gallery","BookOpen",exampleGallery,"File"],
    ["Guided examples","BookOpenText",guidedExamples,"File"],
    ["Open Steeplechase example","ChartNoAxesCombined",openSteeplechase,"File"],
    ["Open Box Office example","TableProperties",openBoxOffice,"File"],
    ["Open Tack Room example","ChartColumn",openTackRoom,"File"],
    ["Open Grandstand pivot example","TableProperties",openGrandstand,"File"],
    ["Chart selected range","ChartColumn",()=>chartDialog(),"Insert"],
    ["New chart sheet","ChartNoAxesCombined",quickChart,"Insert · F11"],
    ["Insert or edit shapes","Grid2X2Plus",()=>shapePanel(),"Insert"],
    ["Insert text box","Type",()=>shapePanel(-1,'textBox'),"Insert"],
    ["Form controls","TableProperties",()=>controlPanel(),"Insert"],
    ["Insert checkbox","Grid2X2Plus",insertCheckbox,"Insert"],
    ["Insert PivotChart","ChartNoAxesCombined",pivotChart,"Insert"],
    ["Insert slicer","ListFilter",()=>slicePanel(false),"Insert"],
    ["Insert timeline","History",()=>slicePanel(true),"Insert"],
    [sparkAt()?"Edit sparklines":"Insert sparklines","ChartLine",sparkDialog,"Insert"],
    [tableAt()?"Table settings":"Create table","Table2",()=>tablePanel(),"Insert","Ctrl T"],
    ["Text date order","ListOrdered",dateOrderPanel,"Data"],
    ["Regional formula settings","DollarSign",dateOrderPanel,"Data"],
    ["Quick Analysis","Zap",quickAnalysis,"Data","Ctrl Q"],
    ["AutoSum","Sigma",()=>autoSum(),"Formulas","Alt ="],
    ["Workbook links","Link",workbookLinksPanel,"Data"],
    ["New comment or reply","Plus",()=>commentEditor(),"Review","Ctrl Shift F2"],
    ["Trace issues · Group errors and differences from saved Excel results","ListTree",()=>agentWorkbench("issues"),"Review"],
    ["Show changes · Follow a cell or range through saved versions","History",showChanges,"Review"],
    ["Compare a range · Check inputs, formulas and results by address","Grid2X2",()=>agentWorkbench("rangeCompare"),"Review"],
    ["Explain a change · Trace a result across workbooks","ChartColumn",()=>agentWorkbench("changes"),"Review"],
    ["Compare records · Find changed table rows by ID","ArrowLeftRight",()=>agentWorkbench("versions"),"Review"],
    ["Check rounding · Compare rounded amounts and a recorded total","ListChecks",()=>agentWorkbench("rounding"),"Review"],
    ["Reconcile tables · Match two lists and compare payments","ArrowRightLeft",()=>agentWorkbench("reconcile"),"Review"],
    ["Check formula patterns · Find missing formulas and hardcoded values","ListChecks",()=>agentWorkbench("patterns"),"Review"],
    ["Ask Khartoum · Ask about the current sheet or a table","Search",()=>agentWorkbench("questions"),"Review"],
    ["Tool session · Local commands and browser agent access","SquareTerminal",()=>agentWorkbench("commands"),"Review"],
    ["Agent workbench · Inspect, compare and review proposals","SquareTerminal",()=>agentWorkbench(),"Review"],
    ["Workbook statistics","ChartColumn",statisticsPanel,"Review","Ctrl Shift G"],
    ["Check performance","Activity",workbookPerformance,"Review"],
    ["Show comments and notes","List",()=>reviewWindow(auditId()),"Review"],
    ["Add or edit note","StickyNote",editNote,"Review","Shift F2"],
    ["Format cells","Grid2X2",()=>formatCellsDialog(),"Format","Ctrl 1"],
    ["Cell styles","Palette",cellStyleGallery,"Format"],
    ["Text alignment and orientation","AlignCenter",()=>formatCellsDialog("Alignment"),"Format"],
    ["Format Painter","PaintRoller",()=>startPainter(),"Format"],
    ["Data form · Find, add, edit and delete records","ClipboardList",dataForm,"Data"],
    ["Analyze data · Ask about totals, rankings and trends","ChartNoAxesCombined",analyzeDataPanel,"Data"],
    ["Find record · Look up and check a table row by key","Search",()=>agentWorkbench('record'),"Data"],
    ["Add calculated column · Preview a new table formula","SquareFunction",()=>agentWorkbench('column'),"Data"],
    ["Column profile · Quality, distribution and missing values","ChartColumn",()=>columnProfilePanel(),"Data"],
    ["Advanced filter","ListFilter",advancedPanel,"Data"],
    ["Reapply filters","RefreshCw",reapplyFilters,"Data"],
    ["Date and region","Clock",dateOrderPanel,"Data"],
    ["Rich text","TextCursorInput",()=>richEditor(),"Format"],
    ["Phonetic guide","BookOpen",phoneticPanel,"Format"],
    ["Connected formulas · Prices, RTD, web and translation","DatabaseZap",connectedPanel,"Data"],
    ["Data model · CUBE reports","Database",modelPanel,"Data"],
    ["Get & Transform · New query","TableColumnsSplit",()=>transformEditor(),"Data"],
    ["From Excel workbook","FileSpreadsheet",()=>transformEditor({from:"workbook"}),"Data"],
    ["Combine files from a folder","FolderOpen",()=>transformEditor({from:"combine"}),"Data"],
    ["Queries & Connections","Database",transformManager,"Data"],
    ["Refresh All","RotateCcw",refreshAllData,"Data","Ctrl Alt F5"],
    ["Refresh selected query or PivotTable","RefreshCw",refreshSelectedData,"Data","Alt F5"],
    ["Data analysis · Analysis ToolPak","ChartNoAxesCombined",analysisPanel,"Data"],
    ["Consolidate ranges","Layers3",consolidatePanel,"Data"],
    ["Live summary · GROUPBY or PIVOTBY","SquareFunction",liveSummaryPanel,"Data"],
    ["Goal Seek","SlidersHorizontal",goalSeekPanel,"What-if analysis"],
    ["Loan planner · Payments and depreciation","DollarSign",loanPlanner,"What-if analysis"],
    ["Solver · Linear, integer and nonlinear optimization","Binary",solverPanel,"Data"],
    ["What-if data table","Table",dataTablePanel,"Data"],
    ["Scenario Manager","ListTree",scenarioManager,"What-if analysis"],
    ["Forecast sheet · FORECAST.ETS","ChartColumnIncreasing",forecastPanel,"Data"],
    [selectedPivot()?"Edit pivot table":"Create pivot table","TableProperties",()=>pivotPanel(),"Data"],
    ...(!selectedPivot()?.filterOnly?[["PivotTable Fields","PanelLeft",()=>pivotFieldsPanel(),"Data"]]:[]),
    ...pivotDetailItems().map(([label,fn,img])=>[label,img,fn,"Data"]),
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
    [current().split?"Remove split":"Split","Grid2X2",toggleSplit,"View"],
    ["Freeze above and left of "+ref(a.x,a.y),"Table2",()=>freezePanes(a.x,a.y),"View"],
    ["Unfreeze panes","Table2",()=>freezePanes(0,0),"View"],
    ["Calculation options · Iteration","RefreshCw",calculationPanel,"Formulas"],
    ["Calculate now","RefreshCw",recalculateWorkbook,"Formulas","F9"],
    ["Calculate sheet","RefreshCw",calculateActiveSheet,"Formulas","Shift F9"],
    ["Show formulas or results","SquareFunction",toggleFormulaDisplay,"View","Ctrl \u0060"],
    ["Local workbooks","FolderOpen",()=>localLibrary(false),"File"],
    ["Version history","History",()=>localLibrary(true),"File"],
    ["Compare with file","ArrowLeftRight",chooseComparison,"File"],
    ["Check Excel compatibility","FileSpreadsheet",()=>compatibilityDialog(),"File"],
    ...(importChecks.get(book)?.formulas?[["Review saved results","ArrowLeftRight",()=>compatibilityDialog(true),"File"]]:[]),
    ...(vaultOrigin?[["Compare sheet with bucket","ArrowLeftRight",()=>dataStudio("objects",{save:"csv",compare:true}),"S3"]]:[]),
    ["Download workbook","Download",backup,"File","Ctrl S"],
    ["Print or save PDF","Printer",printDialog,"File","Ctrl P"],
    ["Export portable HTML workbook","PackageOpen",portableDialog,"File"],
    ["Export as Excel","FileSpreadsheet",() => excelDownload(),"File"],
    ["Export as Excel template","FileSpreadsheet",() => excelDownload(false,true),"File"],
    ...(book.importKind||book.importWarnings?.length?[["Workbook import","FileSpreadsheet",reportImport,"File"]]:[]),
    ["Keyboard shortcuts","Keyboard",showShortcuts,"Help","Ctrl /"]
  ])actions.push({label,image,run:open(run),note,key});
  book.sheets.forEach((s,i)=>{if(!s.hidden)actions.push({label:s.name,image:"Sheet",note:"Sheet",run:open(()=>switchTo(i))})});
  for(const s of book.sheets)if(!s.hidden)for(const t of s.tables||[])actions.push({label:t.name,image:'Table2',note:s.name+' · '+selectionAddress(t.range),run:open(()=>goTo(t.name))});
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
  return dark(fg)?"color-mix(in srgb, "+fg+" 27%, white)":fg;
}
