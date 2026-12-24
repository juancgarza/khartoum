"use strict";
function copyValue(name,value,long=false){
  const field=textInput(name,value,"textarea");
  if(!long){field.rows=1;field.className="copy-command"}
  field.readOnly=true;
  field.spellcheck=false;
  field.addEventListener("click",()=>field.select());
  const note=element("span","copy-status");
  note.setAttribute("role","status");
  const copy=button("Copy "+name,"Copy",async()=>{
    try{
      await navigator.clipboard.writeText(value);
      note.textContent="Copied";
      copy.innerHTML=icon("Check");
      setTimeout(()=>{note.textContent="";copy.innerHTML=icon("Copy")},2000);
    }catch{
      field.focus();field.select();note.textContent="Select and copy";
    }
  });
  copy.type="button";
  const title=group(element("label","caption",name),flexSpace(),note,copy);
  const row=element("div","copy-value");
  row.append(title,field);
  return row;
}
function connections(){
  if(document.querySelector("dialog.connections[open]"))return;
  const ui=studioDialog(vaultOrigin?"Local Vault":"Work offline");
  ui.dialog.classList.add("connections");
  const status=element("div","connection-status");
  status.setAttribute("role","status");
  const detail=element("div","connection-list");
  const abort=new AbortController();
  ui.dialog.addEventListener("close",()=>abort.abort(),{once:true});
  const refresh=action("Check again",()=>check(),"","RefreshCw");
  refresh.hidden=!vaultOrigin;
  ui.footer.prepend(refresh);
  ui.cancel.hidden=true;
  ui.content.append(status,detail);
  ui.open("Done",()=>{});
  if(demoProfile)ui.footer.prepend(action("Demo guide",sampleGuide,"","BookOpen"));
  if(!vaultOrigin){
    status.append(iconSpan("HardDrive"),element("b","","On this device"));
    const url="http://127.0.0.1:6389/_vault/app";
    const link=element("a","","Open local Vault");
    link.href=url;link.target="_blank";link.rel="noreferrer noopener";
    detail.append(element("p","","The worksheet, Blood macros and embedded SQLite run in your browser. Data in a file tab stays separate from the local service."),
      element("p","","To use buckets, Redis or server SQL, run the launcher from the project folder. Download your workbook first if you want to open it there."),
      copyValue("Start Vault","./launch.sh"),copyValue("Local address",url),link);
    return;
  }
  async function check(){
    const port=location.port||"80";
    const host="127.0.0.1:"+port;
    const base="http://"+host;
    refresh.disabled=true;
    status.replaceChildren(iconSpan("Activity"),element("b","","Checking "+host+"…"));
    detail.replaceChildren();
    try{
      const info=await vaultAPI("health",null,abort.signal);
      if(info.service!=="Vault")throw Error("The service did not identify itself as Vault.");
      status.replaceChildren(iconSpan("Activity"),element("b","",host),flexSpace(),
        element("span","connection-ready","Connected"));
      const pg="psql -X postgresql://local@"+host;
      detail.append(element("p","",info.signedS3?"S3 signing is on. Use your local Vault keys in the AWS CLI.":"S3 accepts unsigned requests."),
        copyValue("SQL · PostgreSQL wire",pg+"/vault"),
        copyValue("Storage catalog · read only",pg+"/catalog"),
        copyValue("Redis · RESP2","redis-cli -h 127.0.0.1 -p "+port),
        copyValue("S3 · list buckets","aws --endpoint-url "+base+"/s3"+(info.signedS3?"":" --no-sign-request")+" s3 ls"),
        element("p","","Use SQLite syntax in both SQL connections. Only S3 supports signing. The other services trust local clients."));
    }catch(e){
      if(abort.signal.aborted)return;
      status.replaceChildren(iconSpan("CircleAlert"),element("b","","Vault unavailable"));
      detail.append(element("p","",e.message),element("p","","Restart Vault with the same storage folder and port, then check again."),copyValue("Start Vault","./launch.sh "+(demoProfile?"--demo ":"")+port));
    }finally{refresh.disabled=false}
  }
  check();
}
