"use strict";

// Subscriptions are session-only. An imported workbook can contain saved
// SQL, but never starts a network request or timer by itself.
let liveLink=null;
function canFollow(link){
  return vaultOrigin&&["catalog","server"].includes(link?.source);
}
function drawFollow(){
  const button=$("followLink");
  button.hidden=!canFollow(current().query);
  const on=!!liveLink;
  button.classList.toggle("following",on);
  button.setAttribute("aria-pressed",String(on));
  const title=on?"Pause live updates":"Start live updates";
  button.setAttribute("aria-label",title);
  button.title=on?title+" · Every "+(liveLink.delay/1000)+"s":title;
  button.innerHTML=icon(on?"Pause":"Radio")+(on?"<span>Live</span>":"");
}
function stopFollowing(message=""){
  if(!liveLink)return;
  clearTimeout(liveLink.timer);
  liveLink.abort.abort();
  liveLink=null;drawFollow();
  if(message)notice(message);
}
function liveUnchanged(s,data){
  if(s.query.height!==data.rows.length+1||s.query.width!==data.columns.length)return false;
  for(const [y,row] of [data.columns,...data.rows].entries()){
    for(const [x,value] of row.entries()){
      if(sqlCell(value)!==(s.rows[y]?.[x]??""))return false;
    }
  }
  return true;
}
function toggleFollow(){
  if(liveLink){stopFollowing("Live updates paused");return}
  const s=current(),link=s.query;
  if(!canFollow(link))return;
  const ui=studioDialog("Follow a linked query");
  const interval=selectInput("Update interval",[[2,"Every 2 seconds"],[5,"Every 5 seconds"],[15,"Every 15 seconds"],[60,"Every minute"]],5);
  ui.content.append(element("p","",s.name+" · "+sourceNames[link.source]),
    labelled("Check for changes",[interval]),element("pre","sql-confirm",link.sql),
    element("p","","Replace the linked cells when the result changes. Editing, switching sheets or closing this tab stops live updates. Undo restores the values from before the first change."));
  ui.open("Start live updates",()=>{
    if(current()!==s||s.query!==link)throw Error("Open the linked sheet again.");
    validQuery(link);
    const sub={s,link,delay:1000*+interval.value,abort:new AbortController(),revision:storageState.latest};
    liveLink=sub;
    drawFollow();
    sub.timer=setTimeout(()=>liveCheck(sub),100);
  });
}
function canUpdateNow(){
  return !document.hidden&&!dirty&&edit.hidden&&!refreshingQueries&&!document.querySelector("dialog[open]");
}
async function liveCheck(sub){
  if(liveLink!==sub)return;
  try{
    if(current()!==sub.s||sub.link!==sub.s.query||storageState.latest!==sub.revision){
      stopFollowing("Live updates paused after edits");return;
    }
    if(!canUpdateNow())return;
    const result=await databaseCall(sub.link.source,"query",sqlRequest(sub.link.sql),sub.abort.signal);
    if(liveLink!==sub||!canUpdateNow()||storageState.latest!==sub.revision)return;
    if(result.truncated||result.columns.length*(result.rows.length+1)>blockLimit)
      throw Error("Limit the result to 50,000 rows and 250,000 cells.");
    if(liveUnchanged(sub.s,result))return;
    sub.updating=true;
    change(()=>updateQuerySheet(sub.s,result));
    sub.updating=false;
    sub.link=sub.s.query;
    sub.revision=storageState.latest;
  }catch(e){
    if(liveLink===sub)stopFollowing("Live updates paused · "+(e.message||String(e)));
  }finally{
    if(liveLink===sub)sub.timer=setTimeout(()=>liveCheck(sub),sub.delay);
  }
}
