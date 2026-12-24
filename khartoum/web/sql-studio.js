"use strict";
function sqlStudio(host){
  const {rail,area}=host.layout(),opts=host.options;
  const dataset=opts.saved?.dataset||opts.dataset;
  if(!vaultOrigin&&["server","catalog","objects"].includes(opts.source))return needsVault(host,"Linked Vault queries");
  const choices=[["sheets",sourceNames.sheets],["local",sourceNames.local]];
  if(vaultOrigin)choices.push(["server",sourceNames.server],["catalog",sourceNames.catalog]);
  if(vaultOrigin&&dataset)choices.push(["objects",sourceNames.objects]);
  if(opts.source==="objects")objectSource(dataset);
  const initial=opts.source||(queryableSheets().length?"sheets":"local");
  const picker=selectInput("Data source",choices,choices.some(([k])=>k===initial)?initial:"local");
  const source=picker.value,db=source==="local"||source==="server";
  const session=host.session,locationKey=sqlLocation(source,dataset);
  const editor=sqlEditor(),sql=editor.field;
  const historyBtn=button("Query history","History",()=>showSqlHistory(host));
  const draftLabel=element("span","draft-label","Draft");draftLabel.hidden=true;
  function saveDraft(){
    const text=sql.value;
    if(!text.trim()){
      session.drafts.delete(locationKey);
      if(session.resume===locationKey)session.resume=null;
      draftLabel.hidden=true;return;
    }
    const entry={source,sql:text,name:resultName,time:new Date().toLocaleTimeString(),start:sql.selectionStart,end:sql.selectionEnd};
    if(source==="objects")entry.dataset=objectSource(dataset);
    if(!session.drafts.has(locationKey)&&session.drafts.size>=20)session.drafts.delete(session.drafts.keys().next().value);
    session.drafts.set(locationKey,entry);
    session.resume=locationKey;draftLabel.hidden=false;
  }
  sql.addEventListener("input",saveDraft);
  function markRun(text,status){
    rememberQuery(session,source,dataset,text,resultName,status);
    const draft=session.drafts.get(locationKey);
    if(status!=="Failed"&&draft?.sql.trim()===text){
      session.drafts.delete(locationKey);
      if(session.resume===locationKey)session.resume=null;
      draftLabel.hidden=true;
    }
  }
  const tables=element("div","studio-rail-list"),saved=element("div","studio-rail-list");
  const info=element("div","studio-rail-info");
  const result=element("div","studio-results"),resultHeader=element("div","studio-result-head");
  const results=element("div","studio-result-body");
  const runBtn=action("Run query",()=>host.run(()=>execute()),"primary","Play");
  const saveBtn=button("Save query","Save",()=>saveSqlDialog(host,source,sql.value.trim(),querySaved,dataset,activeQuery));
  const title=element("b","studio-query-label","Query");
  const cellBtn=button("Insert cell parameter","Grid2x2Plus",()=>insertSQLParam(editor,syncRun));
  const bar=group(title,draftLabel,flexSpace(),element("kbd","","Ctrl ↵"),historyBtn,cellBtn,saveBtn,runBtn);bar.classList.add("sql-actions");
  const cancel=action("Cancel",()=>queryAbort?.abort(),"outline","X");cancel.hidden=true;bar.append(cancel);
  const open=(source,extra={})=>host.go("sql",{source,dataset,...extra});
  const imported=(source,table,info)=>open(source,{table,info});
  const importBtn=action("Import range",()=>sqlImportDialog(host,source,imported),"outline","FileInput");
  const downloadBtn=action("Save .sqlite",()=>host.run(async()=>{
    const bytes=source==="local"?databaseBytes():await vaultAPI("database.sqlite");
    if(!bytes.length)throw Error("Create a table before downloading a database.");
    download(source==="local"?book.database.name:"vault.sqlite",bytes,"application/vnd.sqlite3")
  }),"","FileDown");
  const newDB=action("Open SQLite",()=>openDatabaseFile(imported),"","FolderOpen");
  const sample=action("Load sample",()=>host.run(seed),"","CirclePlus");
  let queryAbort=null,schemas=[],selected="",resultName="Query";
  let activeQuery=book.queries?.includes(opts.saved)?opts.saved:null;
  picker.onchange=()=>{
    const restore=session.drafts.get(sqlLocation(picker.value,dataset));
    open(picker.value,restore?{restore}:{});
  };
  const sources=element("div","sql-rail-scroll"),tableHeading=element("h2","studio-label","Tables & views");
  const search=textInput("Find tables or queries","","search"),empty=element("p","studio-hint","No matches");
  search.spellcheck=false;search.hidden=empty.hidden=true;
  sources.append(tableHeading,tables,saved,empty);
  rail.classList.add("sql-rail");
  rail.append(labelled("Source",[picker]),info,search,sources);
  search.oninput=filterSources;
  search.onkeydown=e=>{
    if(e.key==="Enter"&&!e.isComposing){
      e.preventDefault();
      sources.querySelector(".studio-rail-list>.studio-item:not([hidden]), .saved-query:not([hidden]) .studio-item")?.click();
    }else if(e.key==="Escape"&&search.value){
      e.preventDefault();search.value="";filterSources();
    }
  };
  const actions=element("div","studio-rail-actions");
  if(source==="objects"){
    const sign=action(host.credentials?"Signed requests":"Local credentials",()=>s3Login(host,async()=>{
      await s3Call(host,"GET");
      sign.lastChild.textContent="Signed requests";
      host.report("Connected · Run your query");
    }),"","LockKeyhole");
    const overview=action("File summary",()=>{
      editor.set(dataset.select?"SELECT COUNT(*) AS records\nFROM S3Object":'SELECT "_key", COUNT(*) AS records\nFROM files\nGROUP BY "_key" ORDER BY records DESC');
      syncRun();host.run(()=>execute());
    },"","FileText");
    actions.append(overview,action("Source options",()=>openObjectQuery(host,dataset),"","Boxes"),sign);
  }
  actions.append(importBtn);
  if(source!=="server")actions.append(newDB);
  if(db)actions.append(downloadBtn);
  rail.append(actions);
  result.append(resultHeader,results);
  area.classList.add("sql-area");area.append(bar,editor.root,result);

  function filterSources(){
    const text=search.value.trim().toLowerCase();
    let tableCount=0,queryCount=0;
    for(const row of tables.children){
      row.hidden=!!text&&(!row.matches(".studio-item")||!row.textContent.toLowerCase().includes(text));
      if(!row.hidden)tableCount++;
    }
    for(const row of saved.querySelectorAll(".saved-query")){
      const item=row.querySelector(".studio-item");
      row.hidden=!!text&&!item.textContent.toLowerCase().includes(text);
      if(!row.hidden)queryCount++;
    }
    tableHeading.hidden=tables.hidden=!tableCount;
    saved.hidden=!queryCount;
    empty.hidden=!!(tableCount+queryCount);
    sources.scrollTop=0;
  }
  function querySaved(item){
    activeQuery=item;selected="";title.textContent=resultName=item.name;
    search.value="";
    displaySchema();
    const draft=session.drafts.get(locationKey);
    if(draft?.sql.trim()===item.sql){
      session.drafts.delete(locationKey);
      if(session.resume===locationKey)session.resume=null;
      draftLabel.hidden=true;
    }
  }
  function drawSaved(){
    saved.replaceChildren(element("h2","studio-label","Saved queries"));
    for(const item of book.queries||[]){
      const link=studioItem(item.name,"FileCode",sourceNames[item.source],item===activeQuery,()=>{
        if(!vaultOrigin&&["server","catalog","objects"].includes(item.source)){host.report("Open with the Vault launcher to run this query.",true);return}
        open(item.source,{saved:item});
      });
      const del=button("Remove "+item.name,"Trash2",()=>studioConfirm("Remove query?",item.name+" will be removed from this workbook.","Remove",()=>{
        change(()=>book.queries.splice(book.queries.indexOf(item),1),true);
        if(activeQuery===item){activeQuery=null;title.textContent=resultName="Query"}
        drawSaved();
      },true));
      const row=group(link,del);row.classList.add("saved-query");saved.append(row);
    }
    search.hidden=!search.value&&tables.childElementCount+(book.queries?.length||0)<8;
    filterSources();
    requestAnimationFrame(()=>{
      if(host.active())sources.querySelector(".selected")?.scrollIntoView({block:"nearest"});
    });
  }
  function displaySchema(){
    tables.replaceChildren();
    for(const [name,type,definition] of schemas){
      if(type!=="table"&&type!=="view")continue;
      const entry=studioItem(name,type==="view"?"Layers3":"Table2",null,selected===name,()=>{
        loadTable(name);
      });
      entry.title=definition||name;tables.append(entry);
    }
    if(!tables.children.length)tables.append(element("p","studio-hint","No tables yet"));
    if(db&&!schemas.some(([name])=>name==="stable_sales"))tables.append(sample);
    drawSaved();
  }
  function defaultQuery(name){
    if(source==="sheets"&&name==="Expenses"&&current().name==="Expenses"&&
      valueAt(0,0)==="Category"&&valueAt(7,0)==="H1 total"&&valueAt(0,9)==="Total expenses"){
      if(innerWidth<640)return 'SELECT "Category", "Jan", "Feb",\n       "Mar", "H1 total"\nFROM "Expenses"\nWHERE "Category" NOT IN (\n  \'Total expenses\', \'Budget\',\n  \'Remaining\')\nORDER BY "H1 total" DESC';
      return 'SELECT "Category", "Jan", "Feb", "Mar", "H1 total"\nFROM "Expenses"\nWHERE "Category" NOT IN (\'Total expenses\', \'Budget\', \'Remaining\')\nORDER BY "H1 total" DESC';
    }
    if(name==="stable_sales")return 'SELECT region, COUNT(*) AS orders, SUM(units) AS units,\n       ROUND(SUM(units * price), 2) AS revenue\nFROM stable_sales\nGROUP BY region ORDER BY revenue DESC';
    if(source==="catalog"&&name==="kv")return "SELECT key, kind, length(value) AS bytes, expires_ms\nFROM kv ORDER BY key LIMIT 500";
    if(source==="catalog"&&name==="streams")return "SELECT key, entry_id, field, value\nFROM streams ORDER BY sort_id DESC, ordinal LIMIT 500";
    if(source==="catalog"&&name==="stream_work")return "SELECT key, group_name, entry_id, owner, deliveries, missing\nFROM stream_work ORDER BY sort_id DESC LIMIT 500";
    if(source==="catalog"&&name==="tags")return "SELECT bucket, object_key, name, value, version_id\nFROM tags ORDER BY bucket, object_key, name LIMIT 500";
    if(source==="catalog"&&name==="events")return "SELECT id, at_utc, operation, bucket, object_key, bytes\nFROM events ORDER BY id DESC LIMIT 500";
    return fastSelect(name);
  }
  function loadTable(name){
    draftLabel.hidden=true;activeQuery=null;search.value="";
    selected=name;resultName=name;title.textContent=name;
    displaySchema();
    editor.set(defaultQuery(name));syncRun();
    return host.run(()=>execute());
  }
  async function schema(){
    if(source==="sheets"){
      schemas=queryableSheets().map(s=>[s.name,"table",s.name+" · "+selectionAddress(tableRange(s))]);
      info.textContent="First row as headers · calculated values";
    }else if(source==="objects"){
      schemas=[[dataset.select?"S3Object":"files","table",datasetLabel(dataset)]];
      if(dataset.sheets)for(const s of queryableSheets())schemas.push([s.name,"table",s.name+" · "+selectionAddress(tableRange(s))]);
      info.textContent=datasetLabel(dataset);
    }else if(source==="catalog"){
      schemas=["objects","tags","versions","buckets","events","notifications","streams","stream_work","kv","members","uploads","parts","bucket_tags","object_tags","upload_tags","checksums","staged_checksums","stream_entries","stream_fields","stream_groups","stream_consumers","stream_pending","stream_stats"].map(t=>[t,["objects","tags","streams","stream_work"].includes(t)?"view":"table","Browse "+t]);
      info.textContent="Read-only storage metadata";
    }else{
      const data=await databaseCall(source,"schema",{},host.signal);
      schemas=data.rows.filter(([name,type])=>(type==="table"||type==="view")&&!/^sqlite_/i.test(name));
      info.textContent=source==="server"?location.host:book.database?book.database.name+" · "+readableSize(book.database.size):"Stored in this workbook";
      downloadBtn.disabled=source==="local"&&!book.database;
    }
    displaySchema();
  }
  async function seed(){
    const payload=salesExample();
    await host.locked("Creating sample table…",()=>databaseCall(source,"tables",payload));
    await schema();await loadTable(payload.table);
  }
  const isWrite=()=>sqlIsWrite(sql.value);
  function syncRun(){
    runBtn.lastChild.textContent=isWrite()?"Run transaction":"Run query";
    runBtn.setAttribute("aria-label",runBtn.lastChild.textContent);
    runBtn.title=runBtn.lastChild.textContent+" (Ctrl+Enter)";
    runBtn.disabled=!sql.value.trim()||isWrite()&&!db;
    saveBtn.disabled=!readSQL(sql.value);
  }
  sql.addEventListener("input",syncRun);
  sql.onkeydown=e=>{
    if((e.ctrlKey||e.metaKey)&&e.key==="Enter"){e.preventDefault();runBtn.click()}
    if(e.key==="Tab"&&!e.shiftKey){e.preventDefault();sql.setRangeText("  ",sql.selectionStart,sql.selectionEnd,"end");sql.dispatchEvent(new Event("input"))}
  };
  async function execute(approved=false){
    const text=sql.value.trim(),write=isWrite();
    if(!text||queryAbort)return;
    if(write&&!db)throw Error("Use Embedded SQLite or Vault SQL to run a transaction.");
    const payload=sqlRequest(text,write);
    if(write&&!approved){
      const count=payload.statements?.length||1;
      const ui=studioDialog("Run transaction?");
      ui.content.append(element("p","",sourceNames[source]+" · "+count+" statement"+(count===1?"":"s")+". Changes commit together."+(source==="server"?"\nServer changes are outside worksheet undo.":"")),
        element("pre","sql-confirm",text));
      ui.ok.classList.add("destructive");
      ui.open("Run transaction",()=>execute(true));
      return
    }
    const started=performance.now(),abort=new AbortController();
    queryAbort=abort;
    const stop=()=>abort.abort();
    host.signal.addEventListener("abort",stop,{once:true});
    runBtn.hidden=true;cancel.hidden=write;
    resultHeader.replaceChildren(element("b","","Results"));results.replaceChildren();
    host.report(write?"Writing transaction…":"Running query…");
    try{
      const data=await host.locked(write?"Writing transaction…":"Running query…",
        ()=>databaseCall(source,write?"execute":"query",payload,abort.signal,{dataset,credentials:host.credentials,report:host.report}));
      if(!host.active())return;
      const elapsed=Math.round(performance.now()-started);
      markRun(text,write?"Committed":data.rows.length.toLocaleString()+" rows");
      if(write){
        await schema();
        renderTransaction(host,resultHeader,results,data,payload);
        host.report("Committed · "+sourceNames[source]+" · "+elapsed+" ms");
      }else{
        const query={source,sql:text};
        if(source==="objects")query.dataset=objectSource(dataset);
        renderSQLResult(host,resultHeader,results,data,query,resultName);
        host.report([opts.info,sourceNames[source],elapsed+" ms",data.truncated?"Limited to 50,000 rows":"",data.plan].filter(Boolean).join("  ·  "));
      }
    }catch(e){
      if(!host.active())return;
      markRun(text,abort.signal.aborted?"Canceled":"Failed");
      results.replaceChildren(studioEmpty("Query stopped",e.message||String(e),...(e.code==="S3Auth"?
        [action("Sign requests",()=>s3Login(host,async()=>{await s3Call(host,"GET");await execute()}),"outline","LockKeyhole")]:[])));
      host.report("Check the statement and run again.",true);
      if(write)throw e
    }finally{
      queryAbort=null;runBtn.hidden=false;cancel.hidden=true;
      host.signal.removeEventListener("abort",stop);syncRun();
    }
  }
  return (async()=>{
    await schema();if(!host.active())return;
    const table=opts.table||(source==="sheets"&&schemas.some(([k])=>k===current().name)?current().name:schemas[0]?.[0]);
    if(opts.restore){
      const item=opts.restore;
      editor.set(item.sql);title.textContent=resultName=item.name||"Query";syncRun();
      if(!item.status){
        draftLabel.hidden=false;session.resume=locationKey;
        sql.setSelectionRange(item.start??0,item.end??0);
      }
      const discard=action("Discard draft",()=>{
        session.drafts.delete(locationKey);if(session.resume===locationKey)session.resume=null;
        open(source);
      },"","Trash2");
      results.append(studioEmpty(item.status?"Ready to run":"Draft restored",
        "Review the statement and run it when ready.",...(item.status?[]:[discard])));
      host.report(sourceNames[source]);
    }else if(opts.saved){
      editor.set(opts.saved.sql);title.textContent=resultName=opts.saved.name;syncRun();
      results.append(studioEmpty("Ready to run","Review the saved query, then run it to load the results."));
    }else if(table){await loadTable(table)}
    else{
      editor.set("SELECT 'Khartoum' AS workbook, 6 * 7 AS answer");syncRun();
      results.append(studioEmpty("Start with your data",db?"Import a worksheet range or load a sample table with twelve sales records.":"Enter values in a visible worksheet first.",
        ...(db?[group(action("Import range",()=>importBtn.click(),"outline","FileInput"),action("Load sample",()=>sample.click(),"primary","CirclePlus"))]:[])));
      host.report(sourceNames[source]);
    }
    if(opts.importRange)importBtn.click()
  })()
}

function renderTransaction(host,head,body,data,payload){
  const list=data.results||[data],requests=payload.statements||[payload];
  const changed=list.reduce((n,r)=>n+(r.changes||0),0);
  const label=changed+" row"+(changed===1?"":"s")+" changed";
  const active=list.findLastIndex(item=>item.columns?.length);
  const picker=selectInput("Statement result",list.map((item,i)=>[i,
    (i+1)+" · "+requests[i].sql.split(/\s/)[0].toUpperCase()+" · "+(item.columns?.length?item.rows.length+" rows"+(item.truncated?" (limited)":""):item.changes+" changes")
  ]),active<0?list.length-1:active);
  function draw(){
    const result=list[+picker.value];
    if(result.columns?.length){
      renderSQLResult(host,head,body,result,null,"Transaction");
    }else{
      head.replaceChildren(element("b","","Transaction"),flexSpace());
      body.replaceChildren(studioEmpty("Transaction committed",label+". Select a table to inspect its contents."));
    }
    if(list.length>1)head.prepend(picker);
  }
  picker.onchange=draw;draw();
}

function renderSQLResult(host,head,body,data,query,name){
  const count=data.rows.length;
  const table=resultTable(data),plot=sqlPlot(data);
  let chart=false;
  const tab=action("Table",()=>show(false),"on","Table2");
  const preview=action("Chart",()=>show(true),"","ChartColumn");
  preview.disabled=!plot;
  preview.title=plot?"Preview chart":"Use labels and a numeric series with at most 4,096 rows";
  const csv=button("Download results as CSV","Download",()=>download(name+".csv",resultCSV(data),"text/csv;charset=utf-8"));
  const target=host.options.saved?.height&&current().name===host.options.saved.name&&current().query?current():null;
  const addSheet=action(target?"Update link":"Link to sheet",()=>host.run(()=>insert(true)),"primary",target?"RefreshCw":"Sheet");
  const snapshot=button("Add values as a new sheet","FilePlus2",()=>insert(false));
  const size=element("span","result-count",count.toLocaleString()+" row"+(count===1?"":"s")+" · "+data.columns.length+" columns");
  function insert(linked){
    if(linked&&data.truncated)throw Error("Use a LIMIT to link a smaller result.");
    if(linked&&target){
      change(()=>updateQuerySheet(target,data,query));
      notice("Updated "+target.name);
    }else addQuerySheet(data,linked?query:null,name+" result",chart?plot.settings():null);
    host.close()
  }
  function show(active){
    chart=active;
    tab.classList.toggle("on",!active);preview.classList.toggle("on",active);
    body.replaceChildren(active?plot.root:table);
    if(active)requestAnimationFrame(plot.render);
  }
  addSheet.disabled=data.truncated||data.columns.length*(count+1)>blockLimit;
  addSheet.hidden=!query;
  snapshot.disabled=data.columns.length*(count+1)>blockLimit;
  if(addSheet.disabled)addSheet.title="Limit the query to 50,000 rows and 250,000 cells including headers.";
  head.replaceChildren(tab,preview,size,flexSpace(),csv,snapshot,addSheet);
  show(false);
}
