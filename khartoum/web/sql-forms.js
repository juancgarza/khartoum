"use strict";
function sqlImportDialog(host,initial,done){
  const ui=studioDialog("Import a worksheet range");
  const sources=[["local","Embedded SQLite"],...(vaultOrigin?[["server","Vault SQL"]]:[])];
  const target=selectInput("Destination",sources,initial==="server"?"server":"local");
  const mode=selectInput("Write mode",[["create","Create new table"],["append","Append rows"],["replace","Replace rows"]],"create");
  const addr=textInput("Input range",selectionAddress(tableRange(current(),true)));
  const name=textInput("Table name",current().name);
  const header=checkBox("First row contains column names",true);
  const preview=element("div","studio-types"),details=element("p");
  const read=()=>{
    const data=sheetTable(current(),rangeOf(addr.value),header.el.checked);
    data.table=name.value.trim();data.mode=mode.value;
    if(!data.table)throw Error("Choose a table name.");
    return data;
  };
  function update(){
    preview.replaceChildren();
    try{
      const data=read();
      details.textContent=data.rows.length.toLocaleString()+" data rows from "+current().name+". "+(mode.value==="replace"?"This transaction deletes all existing rows in the destination table.":"Only calculated values will be imported.");
      for(let i=0;i<data.columns.length;i++){
        const tag=element("div");
        tag.append(element("span","",data.columns[i]),element("code","",data.types[i]));preview.append(tag);
      }
      ui.ok.disabled=false;ui.err.textContent="";
      ui.ok.classList.toggle("destructive",mode.value==="replace");
      ui.ok.textContent=mode.value==="replace"?"Replace rows":"Import range";
    }catch(e){ui.err.textContent=e.message;ui.ok.disabled=true}
  }
  ui.content.append(group(labelled("Destination",[target]),labelled("Write mode",[mode])),
    group(labelled("Table name",[name]),labelled("Range",[addr])),header.row,preview,details);
  for(const input of [addr,name,mode,header.el])input.oninput=update;
  ui.open("Import range",async()=>{
    const data=read(),dest=target.value;
    const result=await databaseCall(dest,"tables",data);
    await done(dest,data.table,"Imported "+result.inserted.toLocaleString()+" rows");
  },addr);
  update();
}
function openDatabaseFile(done){
  const input=element("input");input.type="file";input.accept=".sqlite,.sqlite3,.db";
  input.onchange=async()=>{
    const file=input.files[0];if(!file)return;
    const ui=studioDialog("Open SQLite database");
    ui.content.append(element("p","",file.name+" · "+readableSize(file.size)),
      element("p","",book.database?"Opening this file replaces the embedded database. You can undo the change.":"Khartoum stores a copy inside the workbook. Use a complete, checkpointed SQLite file."));
    ui.open("Open database",async()=>{
      if(file.size>33554432)throw Error("Choose a SQLite file up to 32 MiB.");
      const bytes=new Uint8Array(await file.arrayBuffer());
      if(new TextDecoder().decode(bytes.subarray(0,16))!=="SQLite format 3\0")throw Error("This file is not a SQLite database.");
      if(bytes[18]===2||bytes[19]===2)throw Error("Use a SQLite backup in DELETE journal mode so all changes are in one file.");
      const {result}=await localSQL("verify",{},bytes);
      const image=storeImage(bytes,file.name.slice(0,256));
      change(()=>{book.database=image},true);
      await done("local",result.rows.find(row=>row[1]==="table")?.[0],"Opened "+file.name);
    });
  };
  input.click();
}
function saveSqlDialog(host,source,sql,done,dataset,current){
  if(!readSQL(sql))throw Error("Save one SELECT, WITH or VALUES query at a time.");
  const ui=studioDialog("Save query");
  const name=textInput("Query name",current?.name||"Query "+((book.queries?.length||0)+1));
  const updating=()=>current&&name.value.trim().toLowerCase()===current.name.toLowerCase();
  const caption=()=>updating()?"Update query":"Save query";
  name.oninput=()=>{ui.ok.textContent=caption()};
  ui.content.append(labelled("Query name",[name]),element("p","",sourceNames[source]+" · "+(current?
    "Keep this name to update the query or enter a new name to save a copy. Existing linked sheets keep their own statements.":
    "This query stays in the workbook until you remove it.")));
  ui.open(caption(),()=>{
    const label=name.value.trim();
    if(!label||label.length>80)throw Error("Use 1–80 characters.");
    if(book.queries?.some(q=>q!==current&&q.name.toLowerCase()===label.toLowerCase()))throw Error("Choose a unique name.");
    if((!updating()&&(book.queries?.length||0)>=100)||sql.length>131072)throw Error("The workbook supports 100 queries up to 128 KiB each.");
    const saved={name:label,source,sql};
    if(source==="objects")saved.dataset=objectSource(dataset);
    change(()=>{
      if(updating())book.queries[book.queries.indexOf(current)]=saved;
      else (book.queries??=[]).push(saved);
    },true);
    done(saved);host.report("Saved "+label);
  },name);
}
function validateQueries(next){
  if(!next?.queries)return;
  if(!Array.isArray(next.queries)||next.queries.length>100)throw Error("Invalid saved queries.");
  for(const q of next.queries){
    if(!q||q.source==="transform"||typeof q.name!=="string"||q.name.length>80)throw Error("Invalid saved query.");
    validQuery({...q,height:1,width:1});
  }
}
