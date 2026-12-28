"use strict";
// The portable envelope comes from the packer. Never serialize the live DOM:
// it may contain drafts, a credential prompt or cached rows from the service.
const portablePrefix="STANDALONE_PREFIX_DATA";
const applicationSource=document.currentScript.textContent;
const snapshotStart='<script id="kh-snapshot" type="application/octet-stream">';
const scriptEnd="</"+"script>";
const originalSnapshot=document.getElementById("kh-snapshot")?.textContent||"";
const maxSnapshot=64*1024*1024;
function snapshotSuffix(){
  if(!originalSnapshot)return "";
  const id=originalSnapshot.split(".",1)[0];
  return ".portable."+(/^[a-f0-9-]{32,36}$/.test(id)?id:"damaged");
}
function snapshotWorkbook(payload=originalSnapshot,sourceTour=payload===originalSnapshot&&
  document.getElementById('kh-program')?.hasAttribute('data-sources-tour')){
  const first=payload.indexOf("."),second=payload.indexOf(".",first+1),third=payload.indexOf(".",second+1);
  const bad=()=>Error("The embedded Khartoum workbook is missing or damaged.");
  if(first<32||first>36||second<=first||third<=second||third>64||payload.length>92*1024*1024)throw bad();
  const id=payload.slice(0,first),length=Number(payload.slice(first+1,second)),crc=Number(payload.slice(second+1,third));
  if(!/^[a-f0-9-]{32,36}$/.test(id)||!Number.isSafeInteger(length)||length<1||length>maxSnapshot)throw bad();
  try{
    const packed=fromBase64(payload.slice(third+1));
    const bytes=Codec.unzlibSync(packed,{out:new Uint8Array(length)});
    if(bytes.length!==length||eventCrc(bytes)!==crc)throw bad();
    // Only the packaged synthetic example embeds an XLSX. Normal exports
    // serialize the workbook without any unreviewed external input caches.
    if(sourceTour)return fromExcel(bytes,'Marquee',true);
    return JSON.parse(new TextDecoder("utf8",{fatal:true}).decode(bytes));
  }catch{throw bad()}
}
function openPortableFile(text){
  // Treat the file as data. Do not load a document, follow links or run any
  // scripts supplied by a file being imported into this instance.
  const start=text.indexOf(snapshotStart);
  if(start<0)throw Error("Choose a portable HTML workbook exported by Khartoum.");
  const data=start+snapshotStart.length,end=text.indexOf(scriptEnd,data);
  if(end<data)throw Error("The portable HTML workbook is incomplete.");
  const sources=text.startsWith('\n<script id="kh-program" '+'data-sources-tour>',end+scriptEnd.length);
  return snapshotWorkbook(text.slice(data,end),sources);
}
function portableFile({database=true,macros=true,queries=true,responses=true}={}){
  const source={...book};
  if(model?.pendingCalculation?.size)source.pendingResults=pendingResults();
  if(!database)delete source.database;
  if(!responses){
    delete source.responses;delete source.savedPrices;delete source.textFiles;
    // Held formula results can contain old replies as well.
    delete source.pendingResults;
  }
  if(!macros)delete source.macros;
  if(!queries){
    delete source.queries;delete source.transforms;
    source.sheets=source.sheets.map(s=>{
      if(!s.workbookSource&&!s.query&&!s.tables?.some(t=>t.queryName))return s;
      const {query,workbookSource,...rest}=s;
      if(s.tables)rest.tables=s.tables.map(({queryName,...table})=>table);
      return rest;
    });
  }
  const bytes=new TextEncoder().encode(serializeBook(source));
  if(bytes.length>maxSnapshot)throw Error("This workbook exceeds 64 MiB. Exclude the embedded database or export a smaller copy.");
  const payload=[newDocumentId(),bytes.length,eventCrc(bytes),toBase64(Codec.zlibSync(bytes,{level:5}))].join(".");
  const header=Codec.unzlibSync(fromBase64(portablePrefix));
  const file=new Blob([header,snapshotStart,payload,scriptEnd,'\n<script id="kh-program">',applicationSource,scriptEnd,"\n</html>\n"],{type:"text/html;charset=utf-8"});
  if(file.size>maxSnapshot)throw Error("The portable file exceeds 64 MiB. Exclude the embedded database or export a smaller copy.");
  return file;
}
function includedItems(){
  const hidden=book.sheets.filter(s=>s.hidden).length;
  return book.sheets.length+" sheet"+(book.sheets.length===1?"":"s")+(hidden?" · "+hidden+" hidden":"");
}
function portableDialog(){
  const ui=studioDialog("Portable workbook");
  ui.content.append(element("p","","Open this HTML file in a browser to edit the workbook offline. It includes the app and all worksheets, including hidden content."),
    element("b","",book.name+" · "+includedItems()));
  const check=checkBox("Include saved macros",true),sql=checkBox("Include saved queries and refresh links",true);
  const db=checkBox("Include embedded SQLite database"+(book.database?" · "+readableSize(book.database.size):""),true);
  if(book.macros?.length)ui.content.append(check.row);
  if(book.queries?.length||book.transforms?.length||book.sheets.some(s=>s.query||s.workbookSource||s.tables?.some(t=>t.queryName))){
    ui.content.append(sql.row,element("p","","Linked results stay in the cells even if you omit queries. Queries may include source files, SQL and transformation steps. Server data needs a local Vault to refresh."));
  }
  const responses=checkBox("Include saved connected formula responses",true);
  if(book.responses?.length||book.savedPrices?.length||book.textFiles?.length)ui.content.append(responses.row,element("p","","Includes complete attached text files, even skipped rows. Clearing this also drops held results. Formulas and source cells remain in the copy."));
  if(book.database)ui.content.append(db.row);
  ui.content.append(element("p","","The copy saves edits in its own browser library. Macros and queries only run on request. Re-export to include later edits."));
  ui.open("Download HTML",()=>{
    const file=portableFile({database:db.el.checked,macros:check.el.checked,queries:sql.el.checked,responses:responses.el.checked});
    download(book.name+".html",file,file.type);
  });
}
function openOriginal(){
  const initial=snapshotWorkbook();
  studioConfirm("Open the original snapshot?",initial.name+" will open as a new copy. Edits in your current copy will remain in its browser library.","Open copy",()=>loadBook(initial));
}
