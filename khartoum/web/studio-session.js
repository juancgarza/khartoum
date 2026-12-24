"use strict";
// Never serialize drafts, console output or recent queries with a workbook.
// Each loaded workbook owns its session, and each open dialog owns its S3 keys.
const studioSessions=new WeakMap();
function studioSession(){
  if(!studioSessions.has(book))studioSessions.set(book,{
    folder:null,redis:{key:demoProfile?"s3:horse-sheets":"",log:"",lines:[],draft:""},
    drafts:new Map(),history:[],resume:null
  });
  return studioSessions.get(book);
}
function sqlLocation(source,dataset){
  return source==="objects"?JSON.stringify(objectSource(dataset)):source;
}
function rememberQuery(session,source,dataset,sql,name,status){
  const id=sqlLocation(source,dataset),item={id,source,sql,name,status,time:new Date().toLocaleTimeString()};
  if(source==="objects")item.dataset=objectSource(dataset);
  session.history=session.history.filter(h=>h.sql!==sql||h.id!==id);
  session.history.unshift(item);
  session.history.length=Math.min(25,session.history.length);
}
function showSqlHistory(host){
  const session=host.session;
  const ui=studioDialog("Query history");
  const list=element("div","sql-history");
  ui.content.append(element("p","","Drafts and the last 25 statements stay in this browser tab until you close the workbook. Opening a statement only fills the editor."),list);
  const items=[...Array.from(session.drafts.values()).reverse(),...session.history];
  const clear=action("Clear history",()=>{
    session.history.length=0;renderList(true);
  },"","Trash2");
  ui.footer.prepend(clear);
  function renderList(hideHistory=false){
    list.replaceChildren();
    for(const item of items){
      if(hideHistory&&item.status)continue;
      const row=element("button","sql-history-item");row.type="button";
      const info=group(iconSpan(item.status?"History":"Pencil"),element("b","",sourceNames[item.source]),
        element("small","",item.status||"Draft"),flexSpace(),element("small","",item.time));
      row.append(info,element("code","",item.sql.slice(0,240)));
      if(item.dataset)row.append(element("small","",datasetLabel(item.dataset)));
      row.onclick=()=>{
        ui.dialog.close();
        host.go("sql",{source:item.source,dataset:item.dataset,restore:item});
      };
      list.append(row);
    }
    clear.hidden=!session.history.length;
    if(!list.childElementCount)list.append(studioEmpty("No statements yet","Run a query to see it here."));
  }
  renderList();ui.open("Done",()=>{});
}
