"use strict";
function fileLabel(key){return key.split("/").filter(Boolean).at(-1)||"object"}
function fileKind(key){
  if(/\.(xlsx|khartoum|tsv|csv|html)$/i.test(key))return "FileSpreadsheet";
  if(/\.(sqlite3?|db)$/i.test(key))return "Database";
  if(/\.(json|jsonl|ndjson)$/i.test(key))return "FileJson";
  if(/\.(jpg|gif|webp|png|jpeg)$/i.test(key))return "FileImage";
  if(/\.(txt|md)$/i.test(key))return "FileText";
  return "File";
}
function studioGrid(headers){
  const wrap=element("div","result-scroll"),table=element("table","sql-table studio-grid");
  const title=table.createTHead().insertRow(),body=table.createTBody();
  for(const label of headers){
    const header=element("th","",label);
    if(!label)header.append(element("span","visually-hidden","Actions"));
    title.append(header);
  }
  wrap.append(table);
  function add(...columns){
    const row=body.insertRow();
    for(const item of columns){
      const cell=row.insertCell();
      if(item instanceof Node)cell.append(item);
      else cell.textContent=item??"";
    }
    return row;
  }
  return {wrap,add};
}
const dateTime=s=>new Date(s).toLocaleString(undefined,{dateStyle:"medium",timeStyle:"short"});

function objectStudio(host){
  const {rail,area}=host.layout();
  const list=element("div","studio-rail-list");
  const actions=element("div","studio-rail-actions");
  const versionBtn=action("Enable versioning",()=>versioning(),"outline","History");
  const auth=action("Local credentials",()=>s3Login(host,reload),"","LockKeyhole");
  const create=action("New bucket",newBucket,"outline","FolderPlus");
  const bucketTitle=element("h2","studio-label","Buckets"),refresh=button("Refresh buckets","RefreshCw",()=>host.run(reload));
  rail.append(group(bucketTitle,flexSpace(),refresh),list,create,actions);
  const notify=action("Stream events",()=>host.run(()=>notificationSettings(host,active)),"","Radio");
  const tagBtn=action("Bucket tags",()=>host.run(()=>editObjectTags(host,active,"",undefined,n=>host.report("Saved "+n+" bucket tags"))),"","Tags");
  const deleteBucket=action("Delete bucket",removeBucket,"","Trash2");
  const transfers=action("Pending uploads",()=>host.run(pending),"","ListRestart");
  actions.append(versionBtn,transfers,notify,tagBtn,deleteBucket,auth);transfers.hidden=versionBtn.hidden=notify.hidden=tagBtn.hidden=deleteBucket.hidden=true;
  const s3=(...args)=>s3Call(host,...args);
  let buckets=[],active=host.session.folder?.bucket||"",prefix=host.session.folder?.prefix||"",mode="",page="",turn=0,history=[],selected="";
  let quickSave=host.options.save,compareNow=!!host.options.compare;
  function promptSave(){
    if(!quickSave)return;
    const initial=quickSave;quickSave=null;
    const modal=document.querySelector(".studio-modal[open]");
    const start=()=>{if(host.active())active?saveWorkbook(initial):newBucket(initial)};
    if(modal)modal.addEventListener("close",start,{once:true});else start();
  }
  function newBucket(initial){
    const thenSave=typeof initial==="string";
    const ui=studioDialog("Create bucket"),name=textInput("Bucket name",buckets.includes("horse-sheets")?"":"horse-sheets");
    const version=checkBox("Keep previous versions",true);
    const events=checkBox("Send upload and delete events to Redis",thenSave);
    const stream=element("p","", "");
    const update=()=>{stream.textContent="Local stream · s3:"+newBucketStream(name.value.trim());stream.hidden=!events.el.checked};
    events.el.onchange=name.oninput=update;update();
    ui.content.append(labelled("Bucket name",[name]),element("p","","Use 3–63 lowercase letters, digits, dots and hyphens."),version.row,events.row,stream);
    ui.open("Create bucket",async()=>{
      const bucket=name.value.trim();await s3("PUT",objectPath(bucket));
      active=bucket;prefix="";
      try{
        if(version.el.checked)await enable(bucket);
        if(events.el.checked){
          await initializeStream(host,bucket);
          host.session.redis.key="s3:"+newBucketStream(bucket);
        }
      }catch(err){
        await reload();host.report("Bucket created. Finish setup in the bucket settings. "+err.message,true);return;
      }
      if(thenSave)quickSave=initial;
      host.showRail(false);await reload();
    },name);
  }
  function enable(bucket){
    return s3("PUT",objectPath(bucket),{versioning:""},'<VersioningConfiguration xmlns="http://s3.amazonaws.com/doc/2006-03-01/"><Status>Enabled</Status></VersioningConfiguration>',{"Content-Type":"application/xml"});
  }
  function removeBucket(){
    const bucket=active;
    studioConfirm("Delete empty bucket?","This removes "+bucket+" and its settings. Vault checks that all objects, versions and multipart uploads are gone first.","Delete bucket",async()=>{
      await s3("DELETE",objectPath(bucket));
      await reload();
    },true);
  }
  function versioning(){
    const bucket=active;
    studioConfirm("Enable versioning?","Keep new versions and delete markers in "+bucket+". Old versions use space until explicitly removed.","Enable",async()=>{
      await enable(bucket);await browse(bucket,prefix);
    })
  }
  function drawRail(){
    list.replaceChildren();
    for(const name of buckets)list.append(studioItem(name,"Box",null,name===active,()=>host.run(()=>browse(name,""))));
    versionBtn.hidden=!active||mode==="Enabled";
    transfers.hidden=notify.hidden=tagBtn.hidden=deleteBucket.hidden=!active;
  }
  async function reload(){
    host.report("Listing buckets…");
    const doc=await s3("GET");
    buckets=s3Rows(doc,"Bucket").map(x=>s3Text(x,"Name"));
    auth.lastChild.textContent=host.credentials?"Signed requests":"Local credentials";
    if(!buckets.includes(active)){active=buckets[0]||"";prefix=""}
    drawRail();
    if(active){await browse(active,prefix);promptSave();return}
    area.replaceChildren(studioEmpty("Create your first bucket","Store workbooks, SQLite snapshots, exports, and other files on this machine.",
      action("Create bucket",newBucket,"primary","FolderPlus")));
    host.report("Local storage · 64 MiB per object");promptSave();
  }
  async function browse(bucket,dir,token="",back=[]){
    const id=++turn;
    const path=objectPath(bucket);
    host.report("Loading "+bucket+"…");
    const [versioning,doc]=await Promise.all([
      s3("GET",path,{versioning:""}),
      s3("GET",path,{"list-type":2,prefix:dir,delimiter:"/","max-keys":100,"continuation-token":token||null})
    ]);
    if(!host.active()||id!==turn)return;
    active=bucket;prefix=dir;page=token;history=back;
    host.session.folder={bucket,prefix:dir};
    mode=s3Text(versioning,"Status");drawRail();
    const folders=s3Rows(doc,"CommonPrefixes").map(node=>s3Text(node,"Prefix"));
    const items=s3Rows(doc,"Contents").map(node=>({
      key:s3Text(node,"Key"),bytes:+s3Text(node,"Size"),modified:s3Text(node,"LastModified"),etag:s3Text(node,"ETag")
    }));
    const next=s3Text(doc,"NextContinuationToken");
    const upload=action("Upload files",chooseFiles,"outline","Upload");
    const save=action("Save workbook",saveWorkbook,"primary","CloudUpload");
    const top=studioTitle(bucket,upload,save);top.classList.add("studio-object-top");
    const prev=button("Previous page","ChevronLeft",()=>host.run(()=>browse(bucket,dir,back.at(-1),back.slice(0,-1))));
    const forward=button("Next page","ChevronRight",()=>host.run(()=>browse(bucket,dir,next,[...back,token])));
    prev.disabled=!back.length;forward.disabled=!next;
    const up=button("Parent folder","ArrowUp",()=>host.run(()=>browse(bucket,dir.replace(/[^/]+\/?$/,""))));
    up.disabled=!dir;
    const search=textInput("Key prefix",dir);
    search.placeholder="Filter by key prefix";
    search.onkeydown=e=>{if(e.key==="Enter"){e.preventDefault();host.run(()=>browse(bucket,search.value))}};
    const searchBtn=button("Filter by prefix","Search",()=>host.run(()=>browse(bucket,search.value)));
    const versions=button("Show version history","History",()=>host.run(()=>allVersions(bucket,dir)));
    const query=action("Query files",()=>openObjectQuery(host,{bucket,prefix:search.value}),"outline query-files","SquareTerminal");
    const tool=group(up,search,searchBtn,query,versions,prev,forward);tool.classList.add("studio-search");
    area.replaceChildren(top,tool);
    const table=studioGrid(["Name","Size","Modified",""]);
    for(const folder of folders){
      const open=action(folder.slice(dir.length)||folder,()=>host.run(()=>browse(bucket,folder)),"file-action","Folder");
      open.title=folder;table.add(open,"—","—","");
    }
    for(const item of items){
      const name=item.key.startsWith(dir)&&dir.endsWith("/")?item.key.slice(dir.length)||item.key:item.key;
      const show=action(name,()=>host.run(()=>details(bucket,item)),"file-action",fileKind(item.key));show.title=item.key;
      const controls=group(button("Download "+item.key,"Download",()=>host.run(()=>fetchObject(bucket,item))),
        button("History of "+item.key,"History",()=>host.run(()=>allVersions(bucket,item.key,true))),
        button("Delete "+item.key,"Trash2",()=>deleteObject(bucket,item)));
      const row=table.add(show,readableSize(item.bytes),dateTime(item.modified),controls);
      if(item.key===selected)row.classList.add("recent-object");
    }
    if(items.length+folders.length)area.append(table.wrap);
    else area.append(studioEmpty(dir?"No matching keys":"This bucket is empty",dir?"Change the prefix or go to the parent folder.":"Upload files or save a version of the current workbook.",
      dir?action("All objects",()=>host.run(()=>browse(bucket,"")),"outline"):action("Upload a file",chooseFiles,"outline","Upload")));
    const badge=mode==="Enabled"?"Versioning on":mode==="Suspended"?"Versioning suspended":"Versioning off";
    host.report([badge,items.length+" files",folders.length+" folders",readableSize(items.reduce((s,o)=>s+o.bytes,0))+" on this page"].join("   ·   "));
  }
  function saveWorkbook(initial){
    const ext0=typeof initial==="string"?initial:"khartoum";
    const suggested=ext=>prefix+(["csv","tsv"].includes(ext)?current().name:book.name)+"."+ext;
    const ui=studioDialog("Save to "+active);
    const types=[["khartoum","Khartoum workbook"],["html","Portable HTML workbook"],["xlsx","Excel workbook"],["csv","Active sheet CSV"],["tsv","Active sheet TSV"]];
    if(book.database)types.push(["sqlite","Embedded database"]);
    const format=selectInput("File format",types,ext0);
    const path=textInput("Object key",suggested(ext0));
    let prior=ext0;
    const unique=checkBox("Only if the key is new",mode!=="Enabled");
    const reviewed=new Map();
    const compare=action("Compare first",async()=>{
      const key=path.value;
      if(!comparisonFile.test(key)){ui.err.textContent="Enter a workbook, CSV or TSV key.";return}
      ui.err.textContent="";ui.ok.disabled=compare.disabled=ui.content.inert=true;
      try{
        const response=await s3("HEAD",objectPath(active,key),{},undefined,{},true);
        if(!host.active()||!ui.dialog.open)return;
        const item={key,modified:response.headers.get("last-modified"),version:response.headers.get("x-amz-version-id"),etag:response.headers.get("etag")};
        const saved=await comparisonItem(active,item);
        if(host.active()&&ui.dialog.open){
          compareCells(saved,null,{close(){ui.dialog.close();host.close()}});
          reviewed.set(key,item.etag);explain();
        }
      }catch(error){
        if(error.status===404)reviewed.set(key,null);
        ui.err.textContent=error.status===404?"This key has no saved version. Choose a different key to compare.":error.message;
      }finally{ui.ok.disabled=compare.disabled=ui.content.inert=false}
    },"outline","ArrowLeftRight");
    ui.dialog.classList.add("save-to-bucket");
    ui.footer.prepend(compare);compare.hidden=ext0==="sqlite";
    const portable=element("p","","Includes the app, all worksheets, saved queries, macros and embedded database. Download the file to use it offline.");
    portable.hidden=format.value!=="html";
    format.onchange=()=>{
      path.value=path.value===suggested(prior)?suggested(format.value):path.value.replace(/\.(khartoum|html|xlsx|tsv|csv|sqlite)$/i,"")+"."+format.value;
      prior=format.value;portable.hidden=prior!=="html";compare.hidden=prior==="sqlite";explain();
    };
    const info=element("p");
    function explain(){
      const effect=mode==="Enabled"?"Saving to an existing key creates a new version.":"Writing an existing key replaces its current contents.";
      info.textContent=effect+(reviewed.has(path.value)?" Vault checks for other changes since your comparison.":"");
    }
    path.oninput=explain;explain();
    ui.content.append(labelled("Format",[format]),labelled("Object key",[path]),unique.row,info,portable);
    ui.open("Save object",async()=>{
      const key=path.value;
      if(!key.trim())throw Error("Enter an object key.");
      const ext=format.value;
      const bytes=ext==="html"?portableFile():ext==="xlsx"?excelBytes():ext==="sqlite"?databaseBytes():ext==="khartoum"?serializeBook():delimited(ext==="csv"?",":"\t",false);
      const mime={xlsx:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",khartoum:"application/json",sqlite:"application/vnd.sqlite3",csv:"text/csv;charset=utf-8",tsv:"text/tab-separated-values;charset=utf-8"}[ext];
      const blob=ext==="html"?bytes:new Blob([bytes],{type:mime});
      if(blob.size>67108864)throw Error("Object size exceeds 64 MiB.");
      const expected=toBase64(await sha256Bytes(await blob.arrayBuffer()));
      const tag=reviewed.get(key);
      const check=unique.el.checked||tag===null?{"If-None-Match":"*"}:tag?{"If-Match":tag}:{};
      const saved=await s3("PUT",objectPath(active,key),{},blob,{"Content-Type":mime,"x-amz-checksum-sha256":expected,...check},true).catch(err=>{
        if(err.status===412&&reviewed.has(key)&&!unique.el.checked)
          throw Error("The bucket changed since your comparison. Compare again before saving.");
        throw err;
      });
      if(saved.headers.get("x-amz-checksum-sha256")!==expected)throw Error("Vault did not confirm this checksum.");
      selected=key;
      await browse(active,key.slice(0,key.lastIndexOf("/")+1));
      host.report("Saved "+key+" · "+readableSize(blob.size)+" · SHA-256 verified");
    },path);
    if(compareNow){compareNow=false;compare.click()}
  }
  function pending(){
    const bucket=active,id=++turn;
    host.showRail(false);
    return pendingTransfers(host,bucket,area,()=>host.active()&&turn===id,
      ()=>browse(bucket,prefix,page,history),folder=>browse(bucket,folder));
  }
  function chooseFiles(){
    const bucket=active;
    pickUpload(host,bucket,prefix,folder=>browse(bucket,folder),pending);
  }
  async function verifiedFile(bucket,item){
    const path=objectPath(bucket,item.key);
    const response=await s3("GET",path,{versionId:item.version},undefined,{"x-amz-checksum-mode":"ENABLED",...(item.etag?{"If-Match":item.etag}:{})},true);
    const bytes=new Uint8Array(await response.arrayBuffer());
    await verifyObjectBytes(host,path,response.headers,bytes);
    return {bytes,response};
  }
  async function comparisonItem(bucket,item){
    const filename=fileLabel(item.key);
    const {bytes}=await verifiedFile(bucket,item);
    const stamp=item.modified?dateTime(item.modified):"";
    return comparisonSource(filename,bytes,bucket+"/"+item.key+" · "+stamp+(item.version?" · "+item.version.slice(-8):""));
  }
  async function compareObject(bucket,item,latest=null){
    const pair=await host.locked("Checking saved data…",async()=>{
      const base=await comparisonItem(bucket,item);
      return [base,latest?await comparisonItem(bucket,latest):null];
    });
    if(!host.active())return;
    host.report(bucket+"   /   "+item.key);
    compareCells(...pair,host.dialog);
  }
  async function fetchObject(bucket,item,open=false){
    const name=fileLabel(item.key),{bytes,response}=await verifiedFile(bucket,item);
    if(!open){download(name,bytes,response.headers.get("Content-Type")||"application/octet-stream");return}
    if(/\.xlsx$/i.test(name))loadBook(fromExcel(bytes,name.slice(0,-5)));
    else if(/\.html$/i.test(name))loadBook(openPortableFile(new TextDecoder().decode(bytes)));
    else if(/\.khartoum$/i.test(name))loadBook(JSON.parse(new TextDecoder().decode(bytes)));
    else if(/\.(csv|tsv)$/i.test(name)){
      const rows=csvRows(new TextDecoder().decode(bytes),/\.tsv$/i.test(name)?"\t":",");
      const values=rows.map(row=>row.map(v=>numeric(v)&&String(+v)===v?v:excelLiteral(v)));
      add(sheet(uniqueName(name.slice(0,-4)),values))
    }else if(/\.(sqlite3?|db)$/i.test(name)){
      await localSQL("verify",{},bytes);
      const image=storeImage(bytes,name);
      change(()=>{book.database=image},true);
      host.go("sql",{source:"local"});return;
    }
    host.close();
  }
  async function details(bucket,item){
    const id=++turn;
    const match=item.etag?{"If-Match":item.etag}:{};
    const response=await s3("HEAD",objectPath(bucket,item.key),{versionId:item.version},undefined,{...match,"x-amz-checksum-mode":"ENABLED"},true);
    const version=response.headers.get("x-amz-version-id")||item.version;
    const tags=response.headers.has("x-amz-tagging-count")?await getObjectTags(host,bucket,item.key,version):[];
    if(!host.active()||id!==turn)return;
    const back=button("Back to bucket","ArrowLeft",()=>host.run(()=>browse(bucket,prefix,page,history)));
    const top=group(back,element("h2","studio-heading",fileLabel(item.key)),flexSpace(),
      action("Download",()=>host.run(()=>fetchObject(bucket,item)),"outline","Download"));
    top.classList.add("studio-object-top");
    const name=fileLabel(item.key);
    if(/\.(khartoum|xlsx|html|csv|tsv|sqlite3?|db)$/i.test(name)){
      top.append(action("Open",()=>studioConfirm("Open "+name+"?",/\.(csv|tsv)$/i.test(name)?"Add the imported values as a new worksheet.":/\.(sqlite3?|db)$/i.test(name)?"Replace the embedded database with this copy.":"This opens a new local copy. Your current workbook stays in the local library.","Open",()=>fetchObject(bucket,item,true)),"primary","FileInput"));
    }
    const box=element("dl","object-info");
    const fields=[["Object key",item.key],["Size",readableSize(item.bytes)],["Updated",dateTime(item.modified)],
      ["Content type",response.headers.get("content-type")],["ETag",response.headers.get("etag")],
      ["Version",response.headers.get("x-amz-version-id")]];
    for(const [k,v] of response.headers){
      if(k.startsWith("x-amz-checksum-")&&k!=="x-amz-checksum-type"){
        const type=response.headers.get("x-amz-checksum-type")==="COMPOSITE"?" (composite)":"";
        fields.push([k.slice(15).toUpperCase()+type,v]);
      }
      if(k.startsWith("x-amz-meta-")&&k!=="x-amz-meta-khartoum-upload")fields.push([k.slice(11),v]);
    }
    for(const [label,value] of fields)if(value)box.append(element("dt","",label),element("dd","",value));
    if(tags.length){
      const tagsBox=element("dd","tag-preview");
      for(const [name,value] of tags)tagsBox.append(element("span","",name+(value?" = "+value:"")));
      box.append(element("dt","","Tags"),tagsBox);
    }
    area.replaceChildren(top,box);
    const operations=group();
    operations.classList.add("object-actions");
    if(selectFile(item.key))operations.append(action("Query file",()=>openObjectQuery(host,{bucket,key:item.key,version:item.version}),"outline","SquareTerminal"));
    if(comparisonFile.test(name))operations.append(action("Compare with workbook",
      ()=>host.run(()=>compareObject(bucket,{...item,version})),"","ArrowLeftRight"));
    if(host.credentials)operations.append(action("Temporary link",()=>host.run(()=>temporaryObjectLink(host,bucket,item.key,version)),"","Link2"));
    operations.append(action("Version history",()=>host.run(()=>allVersions(bucket,item.key,true)),"","History"),
      action("Edit tags",()=>host.run(()=>editObjectTags(host,bucket,item.key,version,()=>details(bucket,item))),"","Tags"),
      action("Copy object",()=>copyFile(bucket,item,version),"","Copy"),
      action("Delete object",()=>deleteObject(bucket,item),"","Trash2"));
    area.append(operations);
    host.report(bucket+"   /   "+item.key);
    if(!item.bytes||!/\.(json|jsonl|ndjson|txt|csv|tsv|md|khartoum|png|gif|webp|jpe?g)$/i.test(name))return;
    const image=fileKind(name)==="FileImage";
    if(image&&item.bytes>8388608)return;
    const preview=await s3("GET",objectPath(bucket,item.key),{versionId:version},undefined,image?match:{...match,range:"bytes=0-16383"},true);
    if(!host.active()||id!==turn)return;
    if(image){
      const blob=URL.createObjectURL(await preview.blob()),img=element("img","studio-image");
      img.onload=img.onerror=()=>URL.revokeObjectURL(blob);
      img.alt=name;img.src=blob;area.append(img)
    }else{
      const text=await preview.text();
      area.append(element("h3","studio-label",item.bytes>16384?"Preview · first 16 KB":"Preview"),element("pre","object-preview",text));
    }
  }
  function copyFile(bucket,item,version){
    const ui=studioDialog("Copy object");
    const dest=selectInput("Destination bucket",buckets,bucket);
    const key=textInput("New key",item.key.replace(/(\.[^./]+)?$/,suffix=>" copy"+(suffix||"")));
    const unique=checkBox("Only if the key is new",true);
    ui.content.append(element("p","",item.key+"\nThe copy includes metadata and tags."),labelled("Destination bucket",[dest]),labelled("New key",[key]),unique.row);
    ui.open("Copy",async()=>{
      if(!key.value.trim())throw Error("Enter a destination key.");
      if(dest.value===bucket&&key.value===item.key)throw Error("Choose a different destination.");
      const headers={"x-amz-copy-source":objectPath(bucket,item.key)+(version?"?versionId="+awsEncode(version):"")};
      if(item.etag)headers["x-amz-copy-source-if-match"]=item.etag;
      if(unique.el.checked)headers["If-None-Match"]="*";
      await s3("PUT",objectPath(dest.value,key.value),{},undefined,headers);
      await browse(dest.value,key.value.slice(0,key.value.lastIndexOf("/")+1));
      host.report("Copied "+key.value);
    },key);
  }
  function deleteObject(bucket,item){
    const version=item.version;
    const detail=version?"Remove this specific version permanently.":mode==="Enabled"?"Create a delete marker. You can recover prior versions in history.":"The current object will be removed.";
    studioConfirm(version?"Delete this version?":"Delete object?",item.key+"\n"+detail,"Delete",async()=>{
      await s3("DELETE",objectPath(bucket,item.key),{versionId:version},undefined,
        !version&&item.etag?{"If-Match":item.etag}:{});
      if(version)await allVersions(bucket,item.key,true);else await browse(bucket,prefix);
    },true);
  }
  async function allVersions(bucket,dir,exact=false){
    const id=++turn;
    const doc=await s3("GET",objectPath(bucket),{versions:"",prefix:dir,"max-keys":1000});
    if(!host.active()||id!==turn)return;
    const back=button("Back to bucket","ArrowLeft",()=>host.run(()=>browse(bucket,prefix)));
    const title=group(back,element("h2","studio-heading","Version history"),flexSpace(),element("span","result-count",bucket));
    const table=studioGrid(["Key","Version","Modified",""]);
    let count=0;
    const latestFiles=new Map();
    for(const row of doc.documentElement.children){
      if(!["Version","DeleteMarker"].includes(row.localName))continue;
      const key=s3Text(row,"Key");if(exact&&key!==dir)continue;
      const item={key,version:s3Text(row,"VersionId"),deleted:row.localName==="DeleteMarker",
        latest:s3Text(row,"IsLatest")==="true",modified:s3Text(row,"LastModified"),bytes:+s3Text(row,"Size"),etag:s3Text(row,"ETag")};
      const title=item.deleted?"Deleted":item.latest?"Current":readableSize(item.bytes);
      const badge=element("span","version-chip"+(item.deleted?" deleted":item.latest?" current":""),title);
      badge.title=item.version;
      const controls=group();
      if(!item.deleted){
        if(item.latest)latestFiles.set(key,item);
        const latest=latestFiles.get(key);
        if(latest&&!item.latest&&comparisonFile.test(key))controls.append(button("Compare "+item.version+" with latest","ArrowLeftRight",
          ()=>host.run(()=>compareObject(bucket,item,latest))));
        controls.append(button("Download version "+item.version,"Download",()=>host.run(()=>fetchObject(bucket,item))));
        if(!item.latest)controls.append(action("Restore",()=>studioConfirm("Restore this version?",key+" will get a new current version from "+dateTime(item.modified)+".","Restore",async()=>{
          const path=objectPath(bucket,key);
          await s3("PUT",path,{},undefined,{"x-amz-copy-source":path+"?versionId="+awsEncode(item.version)});
          await browse(bucket,prefix);
        }),"outline","RotateCcw"));
      }
      controls.append(button("Delete version "+item.version,"Trash2",()=>deleteObject(bucket,item)));
      const name=item.deleted?element("span","",key):action(key,()=>host.run(()=>details(bucket,item)),"file-action",fileKind(key));
      const time=element("span","",dateTime(item.modified));time.title=item.version;
      table.add(name,badge,time,controls);count++;
    }
    area.replaceChildren(title,count?table.wrap:studioEmpty("No versions found","Try another prefix or upload an object."));
    host.report(count+" versions and delete markers"+(s3Text(doc,"IsTruncated")==="true"?" · Limited to first 1,000 results. Narrow the prefix.":""));
  }
  return reload();
}
