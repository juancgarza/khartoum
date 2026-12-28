"use strict";
let printPreview=null;
function paperRules(pref){
  const style=element("style");
  style.id="paper-rules";
  style.textContent="@page { size: "+(pref.paper==="Letter"?"letter":"A4")+" "+(pref.orientation==="landscape"?"landscape":"portrait")+"; margin:0; }";
  return style;
}
function discardPrint(){
  $("printout")?.remove();$("paper-rules")?.remove();
  document.body.classList.remove("printing");
}
function preparePrint(plan){
  discardPrint();
  const output=element("div");output.id="printout";
  for(let i=0;i<plan.pages.length;i++)output.append(renderPaper(plan,i));
  document.head.append(paperRules(plan.pref));document.body.append(output);
  document.body.classList.add("printing");
}
window.addEventListener("afterprint",discardPrint);
window.addEventListener("beforeprint",()=>{
  if($("printout")||!window.khartoumReady)return;
  try{
    if(printPreview&&!printPreview.plan)throw Error("Review the page settings first.");
    preparePrint(printPreview?.plan||printPlan(groupedSheets().length?"group":"sheet",printPreferences(current())));
  }catch(e){
    discardPrint();
    const error=element("p","",e.message);error.id="printout";document.body.append(error);
    document.body.classList.add("printing");
  }
});
function printDialog(startPage){
  const fromSheet=Number.isInteger(startPage);
  if(printPreview)return;
  const session={plan:null,at:0},src=current(),originalIndex=book.index;
  const prefs=printPreferences(src),range=rect();
  const dialog=element("dialog","print-window");
  dialog.setAttribute("aria-label","Print preview");
  const end=button("Close print preview","X",()=>dialog.close());
  const total=element("span","page-counter");
  total.setAttribute("role","status");
  const goBack=button("Previous page","ChevronLeft",()=>turn(-1));
  const goNext=button("Next page","ChevronRight",()=>turn(1));
  const goPrint=action("Print / Save PDF",()=>{
    if(!session.plan)return;
    try{preparePrint(session.plan);window.print()}
    catch(e){discardPrint();error.textContent=e.message}
  },"primary","Printer");
  const head=group(end,element("h2","","Print preview"),flexSpace(),goBack,total,goNext,flexSpace(),goPrint);
  head.classList.add("print-top");
  const body=element("div","print-body"),canvas=element("div","print-stage");
  const panel=element("aside","print-form");
  const chosen=groupedSheets();
  const scope=selectInput("Print area",[["sheet","Current sheet"],...(chosen.length?[["group","Grouped worksheets ("+chosen.length+")"]]:[]),["selection","Selection · "+selectionAddress(range)],["all","All visible sheets"],["ignore","Ignore saved print areas"]],chosen.length&&!fromSheet?"group":"sheet");
  const paper=selectInput("Paper size",["A4","Letter"],prefs.paper);
  const orient=selectInput("Orientation",[["portrait","Portrait"],["landscape","Landscape"]],prefs.orientation);
  const fit=selectInput("Scaling",[["width","Fit all columns to width"],["page","Fit sheet to one page"],["actual",src.page?.scale?"Scale to "+src.page.scale+"%":"Actual size"]],prefs.fit);
  const fields=group(labelled("Paper",[paper]),labelled("Orientation",[orient]));
  const placement=selectInput("Chart placement",[["auto","Automatic"],["sheet","Worksheet positions"],["below","Below worksheet"]],prefs.chartLayout||"auto");
  const placementField=labelled("Chart placement",[placement]);
  const options=element("div","print-options"),checks={};
  for(const [key,caption] of [["grid","Gridlines"],["headings","Row and column labels"],["repeat",src.page?.rows||src.page?.columns?"Repeat print titles":"Repeat first visible row"],["titles",src.page?.headers?"Show headers and footers":"Sheet name and page number"],["charts","Include charts"]]){
    const item=checkBox(caption,prefs[key]);checks[key]=item.el;options.append(item.row);
  }
  const note=element("div","print-summary");
  const error=element("p","print-problem");error.setAttribute("role","alert");
  const saveSetup=action("Save page setup",()=>{
    if(!session.plan||current()!==src||book.index!==originalIndex)return;
    try{
      const prefs=read();
      change(()=>{
        for(const [i,s] of book.sheets.entries()){
          if(scope.value==="all"?!s.hidden:scope.value==="group"?chosen.includes(i):i===book.index)s.print={...prefs};
        }
      },true);
      note.textContent=scope.value==="all"?"Saved for visible sheets":scope.value==="group"?"Saved for grouped sheets":"Saved for "+src.name;
    }catch(e){error.textContent=e.message}
  },"outline","Save");
  function read(){
    return {paper:paper.value,orientation:orient.value,fit:fit.value,...(placement.value==="auto"?{}:{chartLayout:placement.value}),...Object.fromEntries(Object.entries(checks).map(([k,el])=>[k,el.checked]))};
  }
  const setup=action("Page setup…",()=>pageDialog(updated=>{
    fit.value=updated.fit;
    fit.options[2].text=src.page?.scale?"Scale to "+src.page.scale+"%":"Actual size";
    for(const [key,caption] of [["repeat",src.page?.rows||src.page?.columns?"Repeat print titles":"Repeat first visible row"],["titles",src.page?.headers?"Show headers and footers":"Sheet name and page number"]]){
      checks[key].parentElement.lastChild.textContent=caption;
      if(updated[key])checks[key].checked=true;
    }
    draw();
  }),"outline","Settings2");
  panel.append(labelled("Print area",[scope]),fields,labelled("Scaling",[fit]),options,placementField,setup,note,error,saveSetup);
  body.append(panel,canvas);dialog.append(head,body);
  function sizePreview(){
    const pad=innerWidth<750?15:38;
    const leaf=canvas.querySelector(".paper-page");
    if(!leaf||!session.plan)return;
    const {width,height}=session.plan.paper;
    const scale=Math.max(.1,Math.min((canvas.clientWidth-pad)/width,(canvas.clientHeight-pad)/height,1.4));
    leaf.style.transform="scale("+scale+")";
    leaf.style.left=Math.round((canvas.clientWidth-width*scale)/2)+"px";
    leaf.style.top=Math.round((canvas.clientHeight-height*scale)/2)+"px";
  }
  function turn(step=0){
    const n=session.plan.pages.length;
    const index=session.at=Math.max(0,Math.min(session.at+step,n-1));
    goBack.disabled=index===0;goNext.disabled=index===n-1;
    total.textContent=(index+1)+" / "+n;
    const page=session.plan.pages[index];
    const count=page.x?Math.round(page.scale*100)+"%":"";
    note.textContent=pageLabel(page)+(count?"   ·   "+count:"");
    canvas.replaceChildren(renderPaper(session.plan,index));sizePreview();
  }
  function draw(){
    error.textContent="";note.textContent="";
    checks.charts.disabled=scope.value==="selection";
    const hasCharts=book.sheets.some((s,i)=>!s.chartSheet&&(s.charts||s.plots?.length)&&
      (scope.value==="all"?!s.hidden:scope.value==="group"?chosen.includes(i):i===book.index));
    placementField.hidden=checks.charts.disabled||!checks.charts.checked||!hasCharts;
    checks.repeat.disabled=fit.value==="page"&&!src.page?.rows&&!src.page?.columns;
    try{
      session.plan=printPlan(scope.value,read(),range);
      session.at=Number.isInteger(startPage)?startPage:0;startPage=null;goPrint.disabled=saveSetup.disabled=false;
      turn();
    }catch(e){
      session.plan=null;error.textContent=e.message;
      goPrint.disabled=goBack.disabled=goNext.disabled=saveSetup.disabled=true;
      total.textContent="0 / 0";canvas.replaceChildren(element("p","",e.message));
    }
  }
  const observer=new ResizeObserver(sizePreview);
  panel.onchange=draw;
  dialog.onkeydown=e=>{
    if(cmdKey(e)&&e.key.toLowerCase()==="p"){e.preventDefault();goPrint.click();return}
    if(e.target.tagName==="SELECT")return;
    if(e.key==="PageDown"||e.key==="PageUp"){
      e.preventDefault();(e.key==="PageUp"?goBack:goNext).click();
    }
  };
  dialog.onclose=()=>{
    observer.disconnect();printPreview=null;discardPrint();dialog.remove();focusGrid();
  };
  printPreview=session;document.body.append(dialog);dialog.showModal();draw();observer.observe(canvas);
}
