"use strict";
function iconSpan(name){
  const span=element("span","studio-icon");span.innerHTML=icon(name);return span;
}
function flexSpace(){return element("div","grow")}
function studioTitle(text,...end){
  return group(element("h2","studio-heading",text),flexSpace(),...end);
}
function studioEmpty(title,detail,...extra){
  const box=element("div","studio-empty");
  box.append(element("b","",title),element("p","",detail),...extra);return box;
}
function studioStat(label,value){
  const tag=element("span","studio-stat");
  tag.append(element("b","",value),element("span","",label));return tag;
}
function studioItem(label,iconName,subtitle,selected,handler){
  const item=button(label,iconName,handler);
  item.className="studio-item"+(selected?" selected":"");
  const body=element("span");body.append(element("b","",label));
  if(subtitle)body.append(element("small","",subtitle));
  item.append(body);return item;
}
function needsVault(host,name){
  const info=element("div","studio-offline");
  const wrap=element("div","studio-launch");
  const help=element("p","",name+" use the local Vault service. Start it from the project directory and open Khartoum at its local address.");
  const link=element("a","primary","Open local Vault");
  link.href="http://127.0.0.1:6389/_vault/app#"+host.section;
  link.target="_blank";link.rel="noreferrer noopener";
  wrap.append(iconSpan("HardDrive"),element("h2","studio-heading","Connect to Vault"),help,element("code","","./launch.sh"),link);
  info.append(wrap);host.body.replaceChildren(info);
}
function studioDialog(title){
  const dialog=element("dialog","studio-modal");
  dialog.setAttribute("aria-label",title);
  const content=element("div","studio-form");
  const err=element("div","studio-problem");err.setAttribute("role","alert");
  const close=button("Close","X",()=>dialog.close());
  close.type="button";
  const top=group(element("h2","",title),flexSpace(),close);
  const cancel=action("Cancel",()=>dialog.close());
  const form=element("form"),footer=group(flexSpace(),cancel);
  const ok=element("button","primary","Save");
  footer.append(ok);form.append(top,content,err,footer);dialog.append(form);
  document.body.append(dialog);
  dialog.onclose=()=>dialog.remove();
  function open(label,fn,focus){
    ok.textContent=label;
    let busy=false;
    dialog.oncancel=e=>{if(busy)e.preventDefault()};
    form.onsubmit=async e=>{
      e.preventDefault();if(busy||ok.disabled)return;
      err.textContent="";busy=ok.disabled=close.disabled=cancel.disabled=content.inert=true;
      try{if(await fn()!==false)dialog.close()}
      catch(e){err.textContent=e.message||String(e)}
      finally{busy=ok.disabled=close.disabled=cancel.disabled=content.inert=false}
    };
    dialog.showModal();focus?.focus();focus?.select?.();
  }
  return {dialog,content,footer,open,ok,err,cancel};
}
function studioConfirm(title,text,caption,task,destructive=false){
  const ui=studioDialog(title);
  ui.content.append(element("p","",text));
  if(destructive)ui.ok.classList.add("destructive");
  ui.open(caption,task);
}

// The SQL workbench, local object browser and key inspector share a dialog
// and the same-origin Vault client. Every action has an explicit initiator.
function dataStudio(section="sql",options={}){
  if(document.querySelector("#studio[open]"))return;
  const dialog=element("dialog","data-studio");
  dialog.id="studio";dialog.setAttribute("aria-label","Data studio");
  const body=element("div","studio-body"),message=element("div","studio-message"),status=element("div","studio-status");
  message.setAttribute("role","status");
  const close=button("Close data studio","X",()=>dialog.close());
  close.className="workspace-close";
  const go=name=>{
    if(blocked)return;
    if(name==="sheet")dialog.close();
    else if(shell.top.dataset.section!==name)switchSection(name);
  };
  const shell=navigation(section,go,()=>studioCommands(go,body),workspaceOrigin());
  const {nav,top}=shell;
  const toggle=button("Show sources","PanelLeft",()=>showRail(!dialog.classList.contains("show-rail")));
  toggle.className="studio-toggle";
  function showRail(visible){
    dialog.classList.toggle("show-rail",visible);
    toggle.setAttribute("aria-expanded",String(visible));
    if(innerWidth<=760){
      const area=body.querySelector(".studio-area");
      if(area)area.inert=visible;
      if(visible)body.querySelector(".sql-rail .selected")?.scrollIntoView({block:"nearest"});
    }
  }
  top.prepend(toggle);top.append(close);
  dialog.append(top,body,status);
  document.body.append(dialog);
  let generation=0,abort,blocked=false,credentials=null;
  const session=studioSession();
  function show(text="",error=false){
    message.textContent=text;
    message.classList.toggle("failed",error);
    message.title=text;
  }
  function layout(){
    const rail=element("aside","studio-rail"),area=element("section","studio-area");
    body.replaceChildren(rail,area);
    body.onclick=e=>{if(!rail.contains(e.target))showRail(false)};
    rail.addEventListener("click",e=>{if(e.target.closest(".studio-item"))showRail(false)});
    return {rail,area};
  }
  async function switchSection(section,options={}){
    if(blocked)return;
    if(section==="sql"&&!Object.keys(options).length&&session.resume){
      const restore=session.drafts.get(session.resume);
      if(restore)options={source:restore.source,dataset:restore.dataset,restore};
    }
    abort?.abort();
    abort=new AbortController();
    const id=++generation,active=()=>dialog.open&&id===generation;
    shell.show(section);
    body.replaceChildren();status.replaceChildren(message);show();
    showRail(false);toggle.hidden=section!=="sql"&&!vaultOrigin;
    function report(text,bad){if(active())show(text,bad)}
    async function run(fn){
      if(!active()||blocked)return;
      try{return await fn()}catch(err){report(err?.message||String(err),true)}
    }
    async function locked(title,fn){
      if(blocked)return;
      blocked=close.disabled=true;report(title);
      dialog.classList.add("working");
      const rail=body.querySelector(".studio-rail");
      nav.inert=true;if(rail)rail.inert=true;
      try{return await fn()}
      finally{blocked=close.disabled=false;dialog.classList.remove("working");nav.inert=false;if(rail)rail.inert=false}
    }
    const host={dialog,body,status,section,options,session,showRail,active,layout,signal:abort.signal,
      get credentials(){return credentials},set credentials(value){credentials=value},
      report,run,locked,go:switchSection,close:()=>dialog.close()};
    if(section!=="sql"&&!vaultOrigin){needsVault(host,section==="objects"?"Object buckets":"Redis keys");return}
    await run(()=>({sql:sqlStudio,objects:objectStudio,redis:redisStudio})[section](host));
  }
  const sizeChange=()=>{
    const area=body.querySelector(".studio-area");
    if(area)area.inert=false;
    showRail(false);
  };
  const narrow=matchMedia("(max-width:760px)");
  narrow.addEventListener("change",sizeChange);
  dialog.oncancel=e=>{
    if(blocked){e.preventDefault();return}
    if(dialog.classList.contains("show-rail")){e.preventDefault();showRail(false)}
  };
  dialog.onclose=()=>{
    credentials=null;
    narrow.removeEventListener("change",sizeChange);
    abort?.abort();shell.dispose?.();dialog.remove();focusGrid();
  };
  dialog.showModal();
  switchSection(section,options);
}

function initStudio(){
  $("followLink").onclick=toggleFollow;
  $("refreshLink").onclick=()=>refreshLinks(false,[current()]);
  if(vaultOrigin&&["#sql","#objects","#redis"].includes(location.hash))
    dataStudio(location.hash.slice(1));
}
function renderDataLink(){
  drawFollow();
  const link=current().query,btn=$("refreshLink");
  btn.hidden=!link;
  if(link)btn.title="Refresh from "+sourceNames[link.source]+(link.at?" · Last run "+new Date(link.at).toLocaleString():"");
}
