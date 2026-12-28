"use strict";
const sections=[
  ["sheet","Sheet","Sheet","Workbook · cells, charts and formulas"],
  ["sql","SQL","SquareTerminal","Data studio · SQLite, tables and queries"],
  ["objects","Buckets","Boxes","S3 · upload, files and versions"],
  ["redis","Redis","KeyRound","Keys, streams and command line"]
];
const themeKey="khartoum.theme";
function changeTheme(next,persist=true){
  const paper=next==="paper";
  document.documentElement.dataset.theme=paper?"paper":"blood";
  for(const btn of document.querySelectorAll(".theme-switch:not([data-react])")){
    const name=paper?"Use Blood theme":"Use Paper theme";
    btn.title=name;btn.setAttribute("aria-label",name);
    btn.innerHTML=icon(paper?"Moon":"Sun");
  }
  document.querySelector('meta[name="theme-color"]')?.setAttribute("content",paper?"#fffefa":"#0a0a0a");
  if(persist)try{localStorage.setItem(themeKey,paper?"paper":"blood")}catch{}
  window.dispatchEvent(new Event("kh-theme"));
}
function toggleTheme(){
  changeTheme(document.documentElement.dataset.theme==="paper"?"blood":"paper");
}
function navigation(where,choose,commands,terminal){
  if(window.khartoumUI)return window.khartoumUI.navigation({
    where,choose,sections,icon,toggleTheme,appearanceDialog,connections,attempt,terminal,
    palette:()=>commandPicker(commands())
  });
  const top=element("div","workspace-bar");
  const heading=element("h1","visually-hidden");
  const mark=element("button","wordmark");
  mark.type="button";mark.title="Appearance";
  mark.setAttribute("aria-label","Khartoum appearance");
  mark.onclick=appearanceDialog;
  mark.innerHTML=BRAND_SVG;
  const nav=element("nav","workspace-nav");
  nav.setAttribute("aria-label","Workspace");
  const go=key=>choose(key);
  for(const [key,label,img] of sections){
    const btn=action(label,()=>go(key),"",img);
    btn.dataset.name=key;
    const n=nav.children.length+1;
    btn.title=label+"   Alt+"+n;
    btn.setAttribute("aria-keyshortcuts","Alt+"+n);
    nav.append(btn);
  }
  function show(key){
    for(const button of nav.children){
      const selected=button.dataset.name===key;
      if(selected)heading.textContent="Khartoum · "+button.textContent;
      button.classList.toggle("on",selected);
      button.setAttribute("aria-pressed",String(selected));
    }
    top.dataset.section=key;
  }
  show(where);
  const jump=button("Command palette","Search",()=>commandPicker(commands()));
  jump.className="command-open";jump.setAttribute("aria-keyshortcuts","F1 Control+Shift+P Meta+Shift+P");
  jump.append(element("span","","Commands"),element("kbd","","F1"));
  const theme=button("Use Paper theme","Sun",toggleTheme);theme.classList.add("theme-switch");
  if(document.documentElement.dataset.theme==="paper"){
    theme.title="Use Blood theme";theme.setAttribute("aria-label",theme.title);theme.innerHTML=icon("Moon");
  }
  top.append(mark,nav,flexSpace(),jump,theme);
  if(terminal)top.append(terminal);
  top.append(heading);
  return {top,nav,jump,show,go};
}

function commandChoices(items,value){
  const q=value.trim().toLowerCase();
  const words=q.split(/\s+/);
  const choices=items.filter(item=>words.every(w=>
    [item.label,item.note,item.hint].join(" ").toLowerCase().includes(w)));
  if(q){
    choices.sort((a,b)=>Number(b.label.toLowerCase().startsWith(q))-Number(a.label.toLowerCase().startsWith(q)));
    if(items.address&&(/^[a-z]{1,3}[1-9]\d{0,6}(?::[a-z]{1,3}[1-9]\d{0,6})?$/i.test(q)||
        items.r1c1&&new RegExp('^'+r1c1Word+'(?::'+r1c1Word+')?$','i').test(q))){
      const label=q.toUpperCase();
      choices.unshift({label:"Go to "+label,note:"Sheet",image:"Crosshair",run:()=>items.address(label)});
    }
  }
  return choices.slice(0,80);
}
function commandPicker(items){
  if(document.querySelector(".command-picker[open]"))return;
  if(window.khartoumUI)return window.khartoumUI.commands({items,commandChoices,icon});
  const dialog=element("dialog","command-picker");
  dialog.setAttribute("aria-label","Commands");
  const input=element("input");input.autocomplete="off";input.spellcheck=false;
  input.placeholder="Find a command, sheet or cell…";
  input.setAttribute("aria-label","Find command");
  input.setAttribute("role","combobox");input.setAttribute("aria-expanded","true");
  input.setAttribute("aria-controls","commandList");
  input.setAttribute("aria-autocomplete","list");
  const list=element("div","command-list");list.id="commandList";list.setAttribute("role","listbox");
  const footer=group(element("kbd","","↑ ↓"),element("span","","Move"),element("kbd","","↵"),element("span","","Run"),flexSpace(),element("kbd","","Esc"),element("span","","Close"));
  footer.classList.add("command-help");
  const row=group(iconSpan("Search"),input,button("Close palette","X",()=>dialog.close()));
  row.classList.add("command-search");
  dialog.append(row,list,footer);document.body.append(dialog);
  let choices=[],highlight=0;
  function move(i){
    if(!choices.length)return;
    highlight=(i+choices.length)%choices.length;
    for(const [index,item] of Array.from(list.children).entries()){
      item.classList.toggle("chosen",index===highlight);
      item.setAttribute("aria-selected",String(index===highlight));
    }
    const chosen=list.children[highlight];
    input.setAttribute("aria-activedescendant",chosen.id);
    chosen.scrollIntoView({block:"nearest"});
  }
  function execute(i){
    const item=choices[i];if(!item)return;
    dialog.close();item.run();
  }
  function draw(){
    choices=commandChoices(items,input.value);
    list.replaceChildren();input.removeAttribute("aria-activedescendant");
    choices.forEach((item,i)=>{
      const entry=element("div","command-row");
      entry.id="command-"+i;entry.setAttribute("role","option");
      entry.append(iconSpan(item.image),element("span","",item.label),flexSpace());
      if(item.note)entry.append(element("small","",item.note));
      if(item.key)entry.append(element("kbd","",item.key));
      entry.onmousedown=e=>e.preventDefault();entry.onclick=()=>execute(i);
      list.append(entry);
    });
    if(!choices.length)list.append(element("p","command-none","No matching command"));
    move(0);
  }
  input.addEventListener("input",draw);
  input.onkeydown=e=>{
    if(e.isComposing)return;
    if(e.key==="Enter"){e.preventDefault();execute(highlight)}
    if(e.key==="ArrowDown"||e.key==="ArrowUp"){e.preventDefault();move(highlight+(e.key==="ArrowUp"?-1:1))}
  };
  dialog.onclose=()=>dialog.remove();
  dialog.addEventListener("click",e=>{
    if(e.target===dialog&&e.clientY<dialog.getBoundingClientRect().top)dialog.close();
  });
  dialog.showModal();draw();input.focus();
}
function workspaceCommands(go){
  return sections.map(([key,label,image,hint],i)=>({
    label:"Open "+label,hint,image,note:"Workspace",key:"Alt "+(i+1),run:()=>go(key)
  })).concat({label:"Appearance",hint:"table settings font density contrast dark light grid spacing compact touch",image:"SlidersHorizontal",note:"View",run:appearanceDialog},
    {label:"Switch to "+(document.documentElement.dataset.theme==="paper"?"Blood":"Paper")+" theme",
    hint:"color dark light display appearance",image:"Sun",note:"View",run:toggleTheme});
}
function installNavigationKeys(){
  window.addEventListener("keydown",event=>{
    if(event.defaultPrevented||event.isComposing||event.repeat)return;
    if(document.querySelector("dialog[open]:not(.data-studio)"))return;
    const bar=document.querySelector(".data-studio[open] .workspace-bar")||document.querySelector("#app>.workspace-bar");
    if(!bar||bar.closest(".working"))return;
    if(event.key==="F6"&&!event.ctrlKey&&!event.altKey&&!event.metaKey&&!bar.closest(".data-studio")){
      // Tab moves between cells. F6 provides a short route out of the grid
      // and back, even with the full formatting toolbar on screen.
      const stops=[".workspace-bar","header","#tools","#bar","#chartStage",...splitFocusStops(),"#pivotFieldList","#navigationPane","#formulaExplanation","footer"]
        .map(s=>typeof s==="string"?document.querySelector("#app "+s):s)
        .filter(el=>el?.getClientRects().length);
      const i=stops.findIndex(el=>el.contains(event.target));
      const next=stops[(i+(event.shiftKey?-1:1)+stops.length)%stops.length];
      if(next.matches('.split-grid')){
        event.preventDefault();event.stopPropagation();
        attempt(()=>activateSplit(splitState.peers.find(peer=>peer.table===next)));return;
      }
      const target=next.matches('[role="grid"]')?next:
        next.querySelector(".workspace-nav .on,#tabs .on,#navigationSearch")||
        [...next.querySelectorAll("button:enabled,input:enabled,select:enabled")].find(el=>el.getClientRects().length);
      if(target){
        event.preventDefault();event.stopPropagation();target.focus({preventScroll:true});
        if(!target.matches('[role="grid"]'))target.scrollIntoView({block:"nearest",inline:"nearest"});
      }
      return;
    }
    if(event.key==="F1"&&!event.altKey||((event.metaKey||event.ctrlKey)&&event.shiftKey&&event.key.toLowerCase()==="p")){
      event.preventDefault();event.stopPropagation();bar.querySelector(".command-open").click();
    }else if(event.altKey&&!event.ctrlKey&&!event.metaKey&&!event.shiftKey&&/^Digit[1-4]$/.test(event.code)){
      event.preventDefault();event.stopPropagation();bar.querySelector(".workspace-nav").children[+event.code.slice(-1)-1].click();
    }
  },true);
}
