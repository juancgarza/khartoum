"use strict";
const sourceNames={transform:"Get & Transform",sheets:"Workbook sheets",local:"Embedded SQLite",server:"Vault SQL",catalog:"Vault catalog",objects:"Bucket files"};
const vaultOrigin=typeof location!=="undefined"&&location.protocol==="http:"&&["localhost","127.0.0.1"].includes(location.hostname)&&location.pathname==="/_vault/app";
const sqlName=name=>'"'+String(name).replaceAll('"','""')+'"';
const fastSelect=name=>'SELECT *\nFROM '+sqlName(name)+'\nLIMIT 500';
const readableSize=n=>n<1024?n+' B':n<1048576?(n/1024).toFixed(1)+' KB':(n/1048576).toFixed(1)+' MB';

async function vaultAPI(route,payload,signal){
  if(!vaultOrigin)throw Error("Open Khartoum through the local Vault launcher to use this connection.");
  const options={signal,redirect:"error",cache:"no-store"};
  if(payload!=null)Object.assign(options,{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify(payload)});
  let response;
  try{response=await fetch("/_vault/"+route,options)}
  catch(e){throw Error(signal?.aborted?"Request canceled.":"Vault is unavailable. Check the local service and try again.")}
  if(response.ok&&["database.sqlite","redis"].includes(route))return new Uint8Array(await response.arrayBuffer());
  const data=await response.json();
  if(!response.ok||data.error)throw Error(data.error||"Vault returned HTTP "+response.status);
  return data;
}
function tableRange(s=current(),selection=false){
  if(selection&&s===current()&&(activeBlock()||a.x!==b.x||a.y!==b.y))return rect();
  const {x,y}=usedBounds(s);
  return [0,0,x,y];
}
function columnLabels(raw){
  const names=new Set();
  return raw.map((label,i)=>{
    const text=String(label??"").trim().replaceAll('\0','').slice(0,36)||"Column "+(i+1);
    let name=text,k=2;
    while(names.has(name.toLowerCase()))name=text+" "+k++;
    names.add(name.toLowerCase());return name;
  });
}
function sheetTable(s,range,hasHeader=true,headings){
  safeArea(...range);
  const [l,t,r,d]=range,i=book.sheets.indexOf(s),width=r-l+1;
  if(width>256||d-t+Number(!hasHeader)>50000)throw Error("Use up to 256 columns and 50,000 data rows.");
  const read=(x,y)=>i===book.index?valueAt(x,y):model.getFormattedCellValue(i,y+1,x+1);
  const columns=columnLabels(headings||seq(width).map(x=>hasHeader?read(l+x,t):col(l+x)));
  const types=seq(width).map(()=>null),rows=[];
  for(let y=t+Number(hasHeader);y<=d;y++){
    const row=[];
    for(let x=l;x<=r;x++){
      const v=read(x,y),num=numberAt(x,y,v,i);
      const val=v===""?null:num??v;
      if(val!=null){
        const type=typeof val==="number"?Number.isSafeInteger(val)?"INTEGER":"REAL":"TEXT";
        const before=types[x-l];
        types[x-l]=type==="TEXT"||before==="TEXT"?"TEXT":type==="REAL"||before==="REAL"?"REAL":"INTEGER";
      }
      row.push(val);
    }
    rows.push(row);
  }
  return {table:s.name,columns,types:types.map(t=>t||"TEXT"),mode:"create",rows};
}
function queryableSheets(){
  return book.sheets.filter(s=>!s.hidden&&!s.query&&!/^sqlite_/i.test(s.name)&&Object.keys(s.rows).length>0);
}
// Sheet names keep priority so adding an Excel table cannot redirect an
// existing query. The same aliases are used by the SQL browser and joins.
function workbookSources(reserved=[]){
  const sheets=queryableSheets();
  const names=new Set([...reserved,...sheets.map(s=>s.name.toLowerCase())]);
  const sources=sheets.map(s=>({s,name:s.name,range:tableRange(s)}));
  for(const s of sheets)for(const t of s.tables||[]){
    const [l,top,r,end]=tableBody(t);
    if(r-l>=256||end-top>=50000)continue;
    let base=t.name.replace(/^sqlite_/i,'t_');
    // Vault accepts up to 160 UTF-8 bytes per SQL identifier.
    if(utf8.encode(base).length>148)base=Array.from(base).slice(0,36).join('');
    let name=base;
    for(let n=1;names.has(name.toLowerCase());n++)name=base+'_table'+(n===1?'':n);
    names.add(name.toLowerCase());
    sources.push({s,t,name,range:[l,top,r,end]});
  }
  return sources;
}
function sqlWorkbookSchema(reserved){
  return workbookSources(reserved).map(({s,t,name,range})=>[name,'table',
    (t?t.name+' · '+s.name+'!':s.name+' · ')+selectionAddress(t?t.range:range)]);
}
function queryTables(reserved){
  let cells=0,namedCells=0;
  const tables=[];
  for(const {s,t,name,range} of workbookSources(reserved)){
    const [l,top,r,d]=range;
    if(t){
      // A second projection of the same cells. Headers come from metadata
      // even when hidden. The totals row must never be aggregated again.
      namedCells+=(r-l+1)*(d-top+1);
      if(namedCells>blockLimit)throw Error("The named tables exceed 250,000 cells. Import a smaller range into Embedded SQLite.");
      const headings=t.columns.map(c=>c.name);
      const data=top<=d?sheetTable(s,range,false,headings):
        {columns:columnLabels(headings),types:headings.map(()=>'TEXT'),mode:'create',rows:[]};
      tables.push({...data,table:name});
    }else{
      cells+=(r+1)*(d+1);
      if(cells>blockLimit||r>=256||d>50000)throw Error("The visible sheets exceed 250,000 cells, 256 columns or 50,000 rows. Import a smaller range into Embedded SQLite.");
      tables.push(sheetTable(s,range));
    }
  }
  if(!tables.length)throw Error("Enter column headings and data on a sheet, or use an embedded database.");
  return tables;
}
function tableShape(table){
  return "CREATE TABLE "+sqlName(table.table)+" ("+table.columns.map((column,i)=>sqlName(column)+" "+table.types[i]).join(", ")+")";
}
async function databaseCall(source,op,payload={},signal,connection={}){
  if(source==="objects"){
    if(op!=="query")throw Error("Bucket queries are read-only.");
    return queryObjects(connection.dataset,payload,signal,connection);
  }
  if(source==="catalog"){
    if(op!=="query")throw Error("The storage catalog is read-only.");
    return vaultAPI("catalog",payload,signal);
  }
  if(source==="server")return vaultAPI(op,op==="schema"?null:payload,signal);
  if(source==="sheets"){
    if(op!=="query")throw Error("Choose a database to write tables.");
    return (await localSQL(op,payload,new Uint8Array(),queryTables(),signal)).result;
  }
  if(source!=="local")throw Error("Unknown data source.");
  const original=book,previous=book.database,bytes=databaseBytes();
  const output=await localSQL(op,payload,bytes,[],signal);
  if(output.image){
    if(book!==original||book.database!==previous)throw Error("The workbook changed. Run the transaction again.");
    const next=storeImage(output.image,previous?.name||book.name.slice(0,242)+".sqlite");
    change(()=>{book.database=next},true);
  }
  return output.result;
}
const sqlDisplay=v=>v==null?"NULL":typeof v==="object"?"base64:"+v.base64:String(v);
function sqlCell(v){
  if(v==null)return "";
  return typeof v==="number"?String(v):excelLiteral(sqlDisplay(v));
}
const sqlHeading={bg:"#53212b",color:"white",bold:true};
function queryRows(data){
  if(!data.columns?.length)throw Error("Run a query that returns columns first.");
  safeArea(0,0,data.columns.length-1,data.rows.length);
  if(data.typed){
    const offset=excelOffset();
    const value=v=>v[0]==='d'?String(+v.slice(1)-offset):transformRaw(v);
    return [data.columns.map(sqlCell),...data.typed.map(row=>row.map(value))];
  }
  return [data.columns.map(sqlCell),...data.rows.map(row=>row.map(sqlCell))];
}
function queryDateStyles(s,data,left=0,top=1){
  if(!data.typed)return;
  for(const [y,row] of data.typed.entries())for(const [x,v] of row.entries()){
    if(v[0]!=='d'&&v[0]!=='t')continue;
    // Preserve explicit worksheet formats on refresh.
    const style=sheetCellStyle(s,left+x,top+y);
    if(!decimalFormat(style))s.styles[ref(left+x,top+y)]={...style,numFmt:transformTimeMask(v)};
  }
}
function queryStyle(s,data){
  queryDateStyles(s,data);
  s.widths??={};
  for(let x=0;x<data.columns.length;x++){
    s.styles[ref(x,0)]??={...sqlHeading};
    s.widths[x]??=Math.max(110,Math.min(285,30+Math.max(data.columns[x].length,...data.rows.slice(0,100).map(r=>sqlDisplay(r[x]).length))*8));
  }
}
function validQuery(link){
  if(link?.source==='transform'){
    if(!Number.isInteger(link.width)||!Number.isInteger(link.height)||link.width>256||link.height>50001)throw Error('Invalid query result size.');
    validTransform(link.plan);safeArea(0,0,link.width-1,link.height-1);return;
  }
  if(!link||typeof link.sql!=="string"||link.sql.length>131072||
    !Object.hasOwn(sourceNames,link.source)||!readSQL(link.sql)||
    !Number.isInteger(link.width)||!Number.isInteger(link.height))throw Error("Invalid worksheet query.");
  safeArea(0,0,link.width-1,link.height-1);
  if(link.source==="objects")objectSource(link.dataset);
}
function linkFor(query,data){
  if(query.source==='transform'){
    const link={source:query.source,plan:structuredClone(query.plan),width:data.columns.length,height:data.rows.length+1,at:Date.now()};
    validQuery(link);return link;
  }
  const link={source:query.source,sql:query.sql,width:data.columns.length,height:data.rows.length+1,at:Date.now()};
  if(link.source==="objects")link.dataset=objectSource(query.dataset);
  validQuery(link);return link;
}
function addQuerySheet(data,query,name,plot=null){
  const base=uniqueName(name.replace(/[\\/:?*\[\]']/g,' ').trim().slice(0,31)||"Query");
  const s=sheet(base,queryRows(data));
  queryStyle(s,data);s.freezeRows=1;
  if(query)s.query=linkFor(query,data);
  if(plot){
    const chart={...plot,fromQuery:true,x:0,y:data.rows.length<=18?data.rows.length+2:2};
    if(data.rows.length>18)chart.x=chart.r+2;
    validatePlot(chart);s.plots=[chart]
  }
  add(s);notice(query?"Linked "+base+" · Refresh from Data":"Added "+base);
}
function updateQuerySheet(s,data,query=s.query){
  const next=queryRows(data),link=s.query;
  const width=data.columns.length,height=next.length;
  const resultArea=[0,0,width-1,height-1];
  if([...(s.tables||[]),...(s.whatIf||[])].some(item=>overlap(item.range,resultArea)))
    throw Error('Make room for the query outside tables and what-if data tables.');
  if(sheetPivots(s).some(view=>overlap(view.range,[0,0,width-1,height-1])))throw Error('Move the PivotTable before refreshing the query.');
  for(const [x,y] of [...(s.merges||[]),...getExtent(s).spills]){
    if(x<width&&y<height)throw Error("Remove the merge or spilled formula at "+s.name+"!"+ref(x,y)+" before refreshing.");
  }
  // Growth can extend into user-authored cells. Never clear data outside
  // the previous result rectangle or cover a neighboring formula.
  for(let y=0;y<height;y++)for(let x=0;x<width;x++){
    if(y<link.height&&x<link.width)continue;
    const addr=ref(x,y);
    if(s.rows[y]?.[x]||s.notes?.[addr]||s.threads?.[addr]||s.links?.[addr]||s.pictures?.[addr])throw Error(s.name+" needs space at "+ref(x,y)+". Move that cell before refreshing.");
  }
  for(let y=0;y<link.height;y++)for(let x=0;x<link.width;x++){
    if(x>=width||y>=height)put(s,x,y,"");
    if(!y&&x>=width)delete s.styles[ref(x,y)];
  }
  for(let y=0;y<height;y++)for(let x=0;x<width;x++)put(s,x,y,next[y][x]);
  s.query=linkFor(query,data);resizeFeedBindings(s,link,s.query);queryStyle(s,data);
  for(const p of s.plots||[])if(p.fromQuery){
    if(height<2||height>4097||p.fields?.some(k=>k>=width))throw Error("The refreshed data no longer fits the linked chart. Edit the chart first.");
    // Follow the result when the chart is still at its automatic anchor.
    const automatic=p.x===0&&p.y===link.height+1||p.x===link.width+1&&p.y===2;
    if(automatic){
      p.x=height<=19?0:width+1;
      p.y=height<=19?height+1:2;
    }
    p.d=height-1;p.r=width-1;validatePlot(p);
  }
  clearBounds(s);
}
