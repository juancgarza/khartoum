// In-memory review of the four connected workspaces. Nothing leaves the frame.
const page=$("app"),view=page;
const fmt=n=>number(n)?Number(n).toLocaleString("en-US"):String(n);
const number=n=>typeof n!=="boolean"&&n!=null&&n!==""&&Number.isFinite(+n);
const sqlDisplay=v=>v==null?"NULL":String(v);
const focusGrid=()=>page.querySelector(".sheet-cells")?.focus({preventScroll:true});
const money=n=>n.toLocaleString("en-US",{style:"currency",currency:"USD",maximumFractionDigits:2,minimumFractionDigits:0});
const gridState={left:45,x:{start:()=>page.clientWidth-6},w:page.clientWidth};
let sheets,tab,at,objects,log,keys,terminal,chosenSource,selection,mode="sheet",historyStack=[],future=[];
let sqlDraft="",snapshot=null,justSaved="",noticeTimer,preset="";
const now=()=>new Date().toLocaleTimeString("en-US",{timeStyle:"medium",hour12:false});
function setUp(){
  sheets=demo().sheets;
  at=innerWidth<640?[1,9]:[3,9];tab=0;
  resetGroups();
  log=[];keys=new Map([["stock:hay","32"],["horse:khartoum","Dressage"],["orders:open","3"]]);
  terminal=["Vault  /  RESP2    Try GET stock:hay or INCR stock:hay."];
  objects=new Map();selection="s3:horse-sheets";chosenSource="Expenses";snapshot=null;
  historyStack.length=0;future.length=0;sqlDraft="";justSaved="";preset="";
  for(const [i,s] of sheets.entries())write(s.name+".csv",data(i));
  write("Stable budget.khartoum",sheets);
}
const current=()=>sheets[tab];
const book={name:"Stable budget",get sheets(){return sheets}};
const maxCols=16384,blockLimit=250000,numeric=number,notice=toast;
function calculated(s){
  return entries({rows:data(sheets.indexOf(s))});
}
function goTo(address){
  const split=address.lastIndexOf("!");
  tab=sheets.findIndex(s=>s.name===address.slice(1,split-1));
  at=[0,0];go("sheet");jumpCell(address.slice(split+1));
}
function addQuerySheet(result,query,name){linkTable(result,name)}
function reviewObject(item,latest=null){
  function source(o){
    const label=o.key+" · v"+o.version;
    if(o.key.endsWith(".csv"))return {label,table:sheet(o.key.slice(0,-4),o.payload)};
    return {label,workbook:{sheets:o.payload}};
  }
  compareCells(source(item),latest?source(latest):null,null,csv=>{
    const ui=panel("Changes CSV",null);
    const copy=textInput("CSV text",csv,"textarea");copy.readOnly=true;
    ui.content.append(copy);ui.footer.replaceChildren(flexSpace(),action("Done",()=>ui.dialog.close(),"primary"));ui.open(copy);
  });
}
function compareLatest(){
  const key=current().name+".csv";
  const saved=objects.get(key)||objects.get("Stable budget.khartoum");
  reviewObject(saved[0]);
}
function valueAt(x,y,i=tab,seen=new Map()){
  const id=[i,x,y].join(",");
  if(seen.has(id))return seen.get(id);
  const input=sheets[i].rows[y]?.[x]??"";
  if(i>=3)return input;
  if(number(input))return Number(input);
  if(typeof input!=="string"||!input.startsWith("="))return input;
  seen.set(id,"#CYCLE!");
  let value;
  try{
    value=previewFormula(input.slice(1),i,(sheet,col,row)=>{
      const v=valueAt(col,row,sheet,seen);
      if(typeof v==="string"&&/^#(DIV\/0!|NAME\?|VALUE!|NUM!|REF!|CYCLE!)$/.test(v))throw Error(v);
      return v;
    });
  }catch(e){value=e.message?.startsWith("#")?e.message:"#VALUE!"}
  seen.set(id,value);return value;
}
function numberAt(x,y){return Number(valueAt(x,y))||0}
function data(i){
  const seen=new Map();
  return sheets[i].rows.map((row,y)=>row.map((_,x)=>valueAt(x,y,i,seen)));
}
function toast(text){
  const box=$("hintBox");clearTimeout(noticeTimer);box.textContent=text;box.hidden=false;
  noticeTimer=setTimeout(()=>box.hidden=true,3000);
}
function write(key,rows){
  const previous=objects.get(key)||[],payload=structuredClone(rows);
  const n=key.endsWith(".csv")?resultCSV({columns:payload[0],rows:payload.slice(1)}):JSON.stringify(payload);
  const version=previous.length+1,time=now(),bytes=new TextEncoder().encode(n).length;
  previous.unshift({key,payload,version,time,bytes});
  objects.set(key,previous);
  const id=Date.now()+"-"+log.length;
  log.unshift({id,time,event:"ObjectCreated:Put",bucket:"horse-sheets",key,bytes,version});
}
function save(which="workbook"){
  justSaved=which==="sheet"?current().name+".csv":"Stable budget.khartoum";
  write(justSaved,which==="sheet"?data(tab):sheets);
  go("objects");toast("Saved "+justSaved+" · Redis received the event");
}
function markChange(x,y,next){
  const row=current().rows[y];
  if(row[x]===next||!y||!x||tab>2)return;
  if(String(next).length>240){toast("Use up to 240 characters in this demo");return}
  if(tab===0&&next!==""&&!number(next)&&!/^=/.test(next)){toast("Enter a number or formula");return}
  historyStack.push([tab,x,y,row[x]]);future.length=0;row[x]=next;
}
function undo(from,to){
  if(!from.length)return;
  const [i,x,y,old]=from.pop();
  tab=i;at=[x,y];
  const row=current().rows[y];to.push([i,x,y,row[x]]);row[x]=old;
  go("sheet");focusGrid();
}
function redrawBudgetPreview(){
  const pair=page.querySelector(".board-plots .pair");
  if(!pair)return;
  gridState.w=page.clientWidth;
  pair.replaceChildren();drawBudget(pair);
}
function sheetPage(){
  const doc=element("header"),title=group(iconSpan("FileSpreadsheet"),element("b","","Stable budget"));
  const undoBtn=button("Undo","Undo2",()=>undo(historyStack,future));
  const redoBtn=button("Redo","Redo2",()=>undo(future,historyStack));
  undoBtn.disabled=!historyStack.length;redoBtn.disabled=!future.length;
  const choices=action("Query sheet",()=>openQuery(current().name),"outline","SquareTerminal");
  const saveBtn=action("Save to bucket",()=>save("sheet"),"primary","CloudUpload");
  const guide=button("Demo guide","BookOpen",()=>sampleGuide("sandbox"));
  guide.id="demo-guide";
  const compare=action("Compare",compareLatest,"review-compare","ArrowLeftRight");
  compare.title="Compare with the latest saved version";
  doc.append(title,element("div","rule"),undoBtn,redoBtn,guide,flexSpace(),compare,choices,saveBtn);
  const bar=element("div");bar.id="bar";
  const address=textInput("Go to cell"),editor=textInput("Formula bar","","textarea");
  editor.spellcheck=false;address.id="address";editor.id="formula";
  const fx=element("em","","ƒx");
  bar.append(address,element("div","rule"),fx,editor);
  const main=element("div","sheet-preview"),table=element("table","sheet-cells");
  table.tabIndex=0;
  table.setAttribute("role","grid");
  table.setAttribute("aria-label",current().name+" worksheet");
  table.setAttribute("aria-description","Arrow keys move. F2 edits. F6 moves between worksheet controls.");
  const cols=Math.max(current().rows[0].length,1),rows=current().rows.length;
  const head=table.createTHead().insertRow();head.append(element("th"));
  head.cells[0].append(element("span","visually-hidden","Row"));
  for(let x=0;x<cols;x++)head.append(element("th","",col(x)));
  const tbody=table.createTBody(),cells=[];
  function paint(){
    const all=data(tab);
    for(let y=0;y<rows;y++)for(let x=0;x<cols;x++){
      const cell=cells[y][x],st=current().styles?.[ref(x,y)]||{};
      const v=all[y][x],numeric=number(v)&&y>0;
      cell.textContent=numeric&&st.format==="currency"?money(+v):typeof v==="boolean"?String(v).toUpperCase():String(v??"");
      cell.classList.toggle("num",numeric||st.align==="right");
      cell.title=cell.textContent;
      cell.setAttribute("aria-label",ref(x,y)+" "+cell.textContent);
    }
    undoBtn.disabled=!historyStack.length;redoBtn.disabled=!future.length;
    redrawBudgetPreview();
  }
  function activate(x,y,jump=false){
    const old=cells[at[1]]?.[at[0]];
    old?.classList.remove("focus");
    old?.removeAttribute("aria-selected");
    at=[Math.min(cols-1,Math.max(0,x)),Math.min(rows-1,Math.max(0,y))];
    [x,y]=at;
    address.value=ref(x,y);
    editor.value=current().rows[y][x]??"";
    editor.readOnly=!x||!y||tab>2;
    cells[y][x].classList.add("focus");
    cells[y][x].setAttribute("aria-selected","true");
    table.setAttribute("aria-activedescendant",cells[y][x].id);
    for(const t of table.querySelectorAll("th.active"))t.classList.remove("active");
    head.cells[x+1].classList.add("active");tbody.rows[y].cells[0].classList.add("active");
    if(jump)cells[y][x].scrollIntoView({block:"nearest",inline:"nearest"});
  }
  for(let y=0;y<rows;y++){
    const row=tbody.insertRow();row.append(element("th","",y+1));cells[y]=[];
    for(let x=0;x<cols;x++){
      const cell=row.insertCell();
      cell.dataset.cell=ref(x,y);
      cell.id="cell-"+cell.dataset.cell;
      cell.setAttribute("role","gridcell");
      const st=current().styles?.[ref(x,y)]||{};
      cell.style.background=st.bg||"";
      cell.style.color=displayColor(st.color||"",st.bg||"");
      if(!y||st.bold)cell.style.fontWeight=650;
      cell.onclick=e=>{if(e.target===cell){activate(x,y);focusGrid()}};
      cell.ondblclick=e=>{if(e.target===cell&&!editor.readOnly)editHere()};
      cells[y].push(cell);
    }
  }
  address.onkeydown=e=>{if(e.key==="Enter"){jumpCell(address.value);e.preventDefault()}};
  function commit(){
    if(editor.readOnly||String(current().rows[at[1]][at[0]])===editor.value)return;
    markChange(...at,editor.value);
    editor.value=current().rows[at[1]][at[0]];
    paint();
  }
  function finish(e){
    e.preventDefault();
    if(e.key==="Escape")editor.value=current().rows[at[1]][at[0]];
    else commit();
    focusGrid();
    const step=e.shiftKey?-1:1;
    if(e.key==="Tab")activate(at[0]+step,at[1],true);
    if(e.key==="Enter")activate(at[0],at[1]+step,true);
  }
  editor.onkeydown=e=>{
    if(!e.isComposing&&["Enter","Escape","Tab"].includes(e.key))finish(e);
  };
  editor.onblur=commit;
  function editHere(start){
    const cell=cells[at[1]][at[0]];
    const input=textInput("Edit "+ref(...at),start??String(editor.value));
    const old=cell.textContent;cell.replaceChildren(input);
    input.className="board-entry";
    input.oninput=()=>{editor.value=input.value};
    input.onblur=()=>{
      editor.value=input.value;cell.textContent=old;
      commit();
    };
    input.onkeydown=e=>{
      e.stopPropagation();
      if(e.isComposing||!["Escape","Tab","Enter"].includes(e.key))return;
      input.onblur=null;cell.textContent=old;
      editor.value=input.value;finish(e);
    };
    input.focus();if(start===undefined)input.select();
  }
  main.onkeydown=e=>{
    if(e.ctrlKey||e.metaKey||e.altKey||e.isComposing)return;
    const key=e.key,d={ArrowUp:[0,-1],ArrowDown:[0,1],ArrowLeft:[-1,0],ArrowRight:[1,0]};
    if(d[key]){e.preventDefault();activate(at[0]+d[key][0],at[1]+d[key][1],true);return}
    if(key==="Tab"&&at[0]+(e.shiftKey?-1:1)>=0&&at[0]+(e.shiftKey?-1:1)<cols){finish(e);return}
    if(editor.readOnly)return;
    if(key==="Delete"||key==="Backspace"){e.preventDefault();editor.value="";commit();return}
    if(key==="Enter"||key==="F2"||key.length===1){
      e.preventDefault();editHere(key.length===1?key:undefined);
    }
  };
  main.append(table);
  const foot=element("footer");
  const tabs=element("div");tabs.id="tabs";
  for(const [i,s] of sheets.entries())tabs.append(action(s.name,()=>{tab=i;at=i?[0,1]:[innerWidth<640?1:3,9];go("sheet")},tab===i?"on":""));
  const looks=action("Appearance",appearanceDialog,"review-look","SlidersHorizontal");
  foot.append(tabs,flexSpace(),element("small","sub","Double-click a value to edit"),looks,action("Reset demo",reset,"","RotateCcw"));
  page.append(doc,bar,main,foot);activate(...at);
  if(!tab){
    const chart=element("div","board-plots");
    main.append(chart);gridState.w=page.clientWidth;
    const group=element("div","pair");chart.append(group);
  }
  paint();
}
function jumpCell(addr){
  const m=/^([a-z])(\d+)$/i.exec(addr.trim());
  if(!m)return toast("Try B2");
  const x=m[1].toUpperCase().charCodeAt(0)-65,y=+m[2]-1;
  const cell=page.querySelector('[data-cell="'+ref(x,y)+'"]');
  if(!cell)return toast("Choose an address in the sample table");
  cell.click();cell.scrollIntoView({block:"nearest",inline:"nearest"});
}

const stream="s3:horse-sheets";
function streamData(){
  const cols=["time","event","bucket","key","bytes","version"];
  return [cols,...log.map(row=>cols.map(k=>row[k]))];
}
function dataset(name){
  if(snapshot&&snapshot.name===name)return snapshot.payload;
  if(name==="files")return objects.get("Expenses.csv")[0].payload;
  if(name===stream)return streamData();
  const i=sheets.findIndex(s=>s.name===name);
  if(i<0)throw Error("Choose a table in the sidebar");
  return data(i);
}
function defaultQuery(name){
  if(name==="Expenses"||name==="Expenses.csv")return 'SELECT "Category", "Jan", "Feb", "Mar", "H1 total"\nFROM "'+name+'"\nWHERE "Category" NOT IN (\'Total expenses\', \'Budget\', \'Remaining\')\nORDER BY "H1 total" DESC';
  return 'SELECT *\nFROM "'+name+'"\nLIMIT 50';
}
// Small, deliberately restricted SELECT grammar for the isolated design
// sandbox. The workbook uses Blood's full SQLite implementation instead.
function queryRows(source){
  // The sample join accepts all six months and any category, including
  // edits to the filter. It always reads the latest CSV version.
  const join=/^\s*select\s+f\.category,\s*f\.(\w+)\s+as\s+saved,\s*e\.\1\s+as\s+current,\s*e\.\1\s*-\s*f\.\1\s+as\s+difference\s+from\s+files\s+f\s+join\s+expenses\s+e\s+on\s+f\.category\s*=\s*e\.category(?:\s+where\s+f\.category\s*=\s*'([^']*)')?\s*;?\s*$/i.exec(source);
  if(join){
    const [cols,...saved]=dataset("files"),live=dataset("Expenses");
    const at=cols.findIndex(v=>String(v).toLowerCase()===join[1].toLowerCase());
    if(at<1)throw Error("Choose a month from Jan to Jun.");
    const rows=[];
    for(const row of saved){
      if(join[2]!==undefined&&row[0]!==join[2])continue;
      const other=live.find(r=>r[0]===row[0]);if(!other)continue;
      const diff=Number(other[at])-Number(row[at]);
      rows.push([row[0],row[at],other[at],Number.isFinite(diff)?diff:null]);
    }
    return {columns:["Category","saved","current","difference"],rows};
  }
  const exclusions=/\s+where\s+"Category"\s+not\s+in\s*\(\s*'Total expenses'\s*,\s*'Budget'\s*,\s*'Remaining'\s*\)/i;
  const details=exclusions.test(source);
  if(details)source=source.replace(exclusions,"");
  const m=/^\s*select\s+(.+?)\s+from\s+("[^"]+"|[\w.:]+)(?:\s+where\s+("[^"]+"|[\w]+)\s*(>=|<=|=|>|<)\s*(-?\d+(?:\.\d+)?|'[^']*'))?(?:\s+order\s+by\s+("[^"]+"|\w+)(?:\s+(asc|desc))?)?(?:\s+limit\s+(\d+))?\s*;?\s*$/i.exec(source.replace(/\s+/g," "));
  if(!m)throw Error("The board supports SELECT columns FROM table, a WHERE comparison, ORDER BY and LIMIT.");
  const unquote=n=>n.replace(/^"|"$/g,"");
  const name=unquote(m[2]),[names,...rows]=dataset(name);
  const field=key=>{
    const index=names.findIndex(s=>String(s).toLowerCase()===unquote(key.trim()).toLowerCase());
    if(index<0)throw Error("Choose a column in "+names.join(", "));
    return index;
  };
  let subset=rows;
  if(details)subset=rows.filter(row=>!["Total expenses","Budget","Remaining"].includes(row[field("Category")]));
  if(m[3]){
    const x=field(m[3]),v=m[5].startsWith("'")?m[5].slice(1,-1):+m[5];
    subset=subset.filter(row=>{
      const a=row[x];
      return ({"=":String(a)===String(v),">=":a>=v,"<=":a<=v,">":a>v,"<":a<v})[m[4]];
    });
  }
  if(m[6]){
    const index=field(m[6]);
    subset.sort((a,b)=>String(a[index]).localeCompare(String(b[index]),"en",{numeric:true})*(m[7]?.toLowerCase()==="desc"?-1:1));
  }
  subset=subset.slice(0,+(m[8]||100));
  const cols=m[1]==="*"?names.map((_,i)=>i):m[1].split(",").map(field);
  return {columns:cols.map(i=>names[i]),rows:subset.map(row=>cols.map(i=>row[i]))};
}
function openQuery(name,item){
  chosenSource=name;snapshot=item||null;sqlDraft="";preset="";go("sql");
}
const examples=[
  ["Live vs saved","files",compareBudgetSQL],
  ["Top 3 costs","Expenses",defaultQuery("Expenses")+" LIMIT 3"],
  ["Inventory totals","Inventory",'SELECT * FROM "Inventory" ORDER BY "Total" DESC']
];
function chooseExample([label,source,sql]){
  preset=label;snapshot=null;chosenSource=source;sqlDraft=sql;go("sql");
}
function linkTable(result,name="Results"){
  if(!result.rows.length){toast("Choose a query with rows");return}
  tab=sheets.findIndex(s=>s.name===name);
  if(tab<0)tab=sheets.length;
  sheets[tab]=sheet(name,[result.columns,...result.rows].map(row=>row.map(v=>String(v??""))));
  at=[0,1];go("sheet");toast("Copied the result into a new tab");
}
function queryPage(rail,area,status){
  const tables=new Set([...(snapshot?[snapshot.name]:[]),...sheets.map(s=>s.name),stream]);
  if(!tables.has(chosenSource))tables.add(chosenSource);
  rail.append(element("h2","studio-label","Tables & views"));
  for(const name of tables){
    const item=studioItem(name,name===stream?"Radio":name.endsWith(".csv")||name==="files"?"Boxes":"Table2",
      name===stream?"Redis":name==="files"?"Latest Expenses.csv":name.endsWith(".csv")?"Bucket file":"Workbook",!preset&&name===chosenSource,()=>openQuery(name,snapshot));
    rail.append(item);
  }
  const presets=element("div","studio-rail-list");
  presets.append(element("h2","studio-label","Saved queries"));
  for(const example of examples)presets.append(studioItem(example[0],"FileCode",null,preset===example[0],()=>chooseExample(example)));
  rail.append(presets);
  const editor=sqlEditor(),head=group(element("b","studio-query-label",preset||chosenSource),flexSpace(),element("kbd","","Ctrl ↵"),action("Run query",run,"primary","Play"));
  head.classList.add("sql-actions");area.classList.add("sql-area");
  const result=element("div","studio-results");
  editor.set(sqlDraft||defaultQuery(chosenSource));
  editor.field.addEventListener("input",()=>{sqlDraft=editor.field.value});
  editor.field.addEventListener("keydown",e=>{if((e.ctrlKey||e.metaKey)&&e.key==="Enter"){e.preventDefault();run()}});
  area.append(head,editor.root,result);
  function run(){
    result.replaceChildren();
    try{
      const data=queryRows(editor.field.value);
      const copy=action("Copy to sheet",()=>linkTable(data),"primary","Table2");
      const label=element("span","result-count",data.rows.length+(data.rows.length===1?" row":" rows")+" · "+data.columns.length+" columns");
      const heading=group(element("b","","Results"),label,flexSpace(),copy);
      heading.classList.add("studio-result-head");
      result.append(heading,resultTable(data));
      status.textContent=data.columns[3]==="difference"?"Expenses.csv v"+objects.get("Expenses.csv")[0].version+"  ×  Expenses   ·   Change D2 in Sheet, then save to the bucket":"Sandbox · SELECT, WHERE, ORDER BY, LIMIT · Try a saved query";
    }catch(e){
      result.append(studioEmpty("Check the query",e.message,action("Reset query",()=>{sqlDraft=examples.find(x=>x[0]===preset)?.[2]||"";go("sql")},"outline")));
      status.textContent="Read-only query preview";
    }
  }
  run();
}
function objectPage(rail,area,status){
  rail.append(element("h2","studio-label","Buckets"),studioItem("horse-sheets","Box","Versioning on",true,()=>go("objects")));
  const actions=element("div","studio-rail-actions");
  actions.append(action("Stream events",()=>{selection=stream;go("redis")},"","Radio"));
  rail.append(actions);
  const button=action("Save workbook",()=>save(),"primary","CloudUpload");
  const top=studioTitle("horse-sheets",button);top.classList.add("studio-object-top");
  const search=textInput("Filter by key prefix"),line=group(search,action("Query files",()=>openQuery("Expenses.csv",{...objects.get("Expenses.csv")[0],name:"Expenses.csv"}),"outline","SquareTerminal"));
  line.classList.add("studio-search");area.append(top,line);
  const list=element("div","object-demo");
  area.append(list);
  const filter=()=>{
    const grid=studioGrid(["Name","Size","Modified","Versions",""]);
    const rows=Array.from(objects.entries()).sort(([a],[b])=>a.localeCompare(b));
    for(const [name,versions] of rows){
      if(!name.toLowerCase().startsWith(search.value.toLowerCase()))continue;
      const item=versions[0];
      const file=action(name,()=>details(name),"file-action","FileSpreadsheet");
      const view=action("History",()=>details(name),"","History");
      const row=grid.add(file,fmt(item.bytes)+" B",item.time,"v"+item.version,group(view));
      if(name===justSaved)row.classList.add("recent");
    }
    list.replaceChildren(grid.wrap);
    status.textContent="Versioning on · "+objects.size+" files · "+log.length+" Redis events";
  };
  search.oninput=filter;
  function details(name){
    const versions=objects.get(name),csv=name.endsWith(".csv");
    const back=action("All objects",()=>go("objects"),"outline","ArrowLeft");
    const header=studioTitle(name,back);header.classList.add("studio-object-top");
    area.replaceChildren(header,element("h3","studio-label","Version history"));
    const grid=studioGrid(["Version","Size","Written",""]);
    grid.wrap.classList.add("review-versions");
    for(const item of versions){
      const open=action(csv?"Query":"Open copy",()=>{
        if(csv)return openQuery(name,{name,payload:item.payload});
        sheets=structuredClone(item.payload);tab=0;at=[1,1];historyStack=[];future=[];go("sheet");toast("Opened version "+item.version);
      },"outline",csv?"SquareTerminal":"FileInput");
      const diff=action("Compare",()=>reviewObject(item,item===versions[0]?null:versions[0]),"","ArrowLeftRight");
      diff.title=item===versions[0]?"Compare with the open workbook":"Compare with the latest stored version";
      const controls=group(open,diff);
      if(item!==versions[0])controls.append(action("Restore",()=>{
        write(name,item.payload);justSaved=name;details(name);toast("Restored as version "+(versions.length));
      },"","History"));
      grid.add("v"+item.version+(item===versions[0]?" · Current":""),fmt(item.bytes)+" B",item.time,controls);
    }
    area.append(grid.wrap);
    status.textContent="horse-sheets / "+name+" · "+versions.length+" versions";
  }
  filter();
}
function redisPage(rail,area,status){
  const filter=textInput("Filter keys");
  const list=element("div","studio-rail-list");
  rail.append(element("h2","studio-label","Keys"),filter,list);
  function draw(){
    list.replaceChildren();
    for(const key of [stream,...keys.keys()]){
      if(!key.toLowerCase().includes(filter.value.toLowerCase()))continue;
      const active=key===stream;
      list.append(studioItem(key,active?"Radio":"KeyRound",active?"stream":"string",key===selection,()=>{selection=key;go("redis")}));
    }
  }
  filter.oninput=draw;draw();
  const header=studioTitle(selection);
  header.classList.add("studio-object-top");
  area.append(header);
  if(selection===stream){
    header.append(action("Consumer groups",reviewGroups,"outline manage-workers","ListChecks"));
    const [columns,...rows]=streamData(),snapshot={columns,rows};
    const buttons=group(action("Query stream",()=>openQuery(stream),"outline","SquareTerminal"),
      action("Copy to sheet",()=>linkTable(snapshot),"primary","Table2"),flexSpace(),element("span","sub",rows.length+" entries"));
    const table=resultTable(snapshot);
    table.classList.add("stream-wide");
    area.append(table,streamCards(snapshot),buttons);
  }else{
    const box=element("pre","object-preview",keys.get(selection));
    area.append(group(element("span","sub","Type · string"),element("span","sub","Expires · Never")),box);
  }
  const terminalBox=element("div","key-terminal");
  const logText=element("pre","key-log",terminal.join("\n"));
  const field=textInput("Redis command"),form=element("div","row console-row");
  field.placeholder="Try XLEN s3:horse-sheets";
  form.append(iconSpan("Terminal"),field,element("button","primary","Run"));
  terminalBox.append(logText,form);area.append(terminalBox);
  logText.scrollTop=logText.scrollHeight;
  form.lastChild.type="button";form.lastChild.onclick=runCommand;
  field.onkeydown=e=>{if(e.key==="Enter")runCommand(e)};
  function runCommand(e){
    e.preventDefault();
    const line=field.value.trim(),[op,key,...rest]=line.split(/\s+/);
    if(!op)return;
    let reply;
    switch(op.toUpperCase()){
      case "GET":reply=keys.get(key)??"(nil)";break;
      case "INCR":{
        const val=Number(keys.get(key)||0);
        if(!Number.isSafeInteger(val)||!key||key===stream){reply="Choose a numeric string key";break}
        reply=String(val+1);keys.set(key,reply);selection=key;break;
      }
      case "SET":
        if(!key||key===stream||!rest.length){reply="Use SET key value";break}
        keys.set(key,rest.join(" "));reply="OK";selection=key;break;
      case "XLEN":reply=key===stream?log.length:0;break;
      case "KEYS":reply=[stream,...keys.keys()].join("  ");break;
      case "PING":reply="PONG";break;
      default:reply="Available in this demo — GET  SET  INCR  XLEN  KEYS  PING";
    }
    terminal.push("› "+line,String(reply));terminal=terminal.slice(-31);
    go("redis");page.querySelector(".key-terminal input").focus();
  };
  status.textContent=keys.size+1+" keys · In-memory demo · GET, SET, INCR, XLEN, KEYS, PING";
}
function reset(){setUp();go("sheet");toast("Sample data reset")}
function commands(){
  const items=workspaceCommands(go);
  for(const [label,image,run] of [
    ["Demo guide","BookOpen",()=>sampleGuide("sandbox")],
    ["Compare cells","ArrowLeftRight",compareLatest],
    ["Save worksheet CSV to bucket","CloudUpload",()=>save("sheet")],
    ["Save workbook to bucket","Boxes",()=>save()],
    ["Query expenses","SquareTerminal",()=>openQuery("Expenses")],
    ["Show upload events","Radio",()=>{selection=stream;go("redis")}],
    ["Reset demo","RotateCcw",reset]
  ])items.push({label,image,run,note:"Demo"});
  for(const example of examples)items.push({label:example[0],image:"FileCode",run:()=>chooseExample(example),note:"Saved SQL"});
  sheets.forEach((s,i)=>items.push({label:s.name,image:"Sheet",note:"Sheet",run:()=>{tab=i;at=[0,0];go("sheet")}}));
  items.address=addr=>{go("sheet");jumpCell(addr)};
  return items;
}
function go(where){
  $("hintBox").hidden=true;
  mode=where;
  page.replaceChildren();page.className=mode==="sheet"?"":"data-studio review-data";
  page.setAttribute("open","");
  const origin=element("div","workspace-origin");
  origin.append(iconSpan("Activity"),"Sandbox");
  const shell=navigation(where,go,commands,origin);
  page.append(shell.top);
  if(mode==="sheet")return sheetPage();
  const body=element("div","studio-body"),rail=element("aside","studio-rail"),area=element("section","studio-area"),status=element("div","studio-status");
  body.append(rail,area);page.append(body,status);
  const toggle=button("Show sources","PanelLeft",()=>page.classList.toggle("show-rail"));toggle.className="studio-toggle";
  shell.top.prepend(toggle);
  area.onclick=()=>page.classList.remove("show-rail");
  ({sql:queryPage,objects:objectPage,redis:redisPage})[where](rail,area,status);
}
setUp();go("sheet");installNavigationKeys();
window.addEventListener("keydown",e=>{
  if(mode!=="sheet"||e.isComposing||!(e.ctrlKey||e.metaKey)||document.querySelector("dialog[open]")||e.target.closest("input,textarea"))return;
  const key=e.key.toLowerCase();
  if(key!=="z"&&key!=="y")return;
  e.preventDefault();
  if(e.shiftKey||key==="y")undo(future,historyStack);else undo(historyStack,future);
});
window.addEventListener("kh-theme",()=>{if(mode==="sheet")go("sheet")});
// Resize charts in place. Rebuilding the page would discard an active edit.
new ResizeObserver(redrawBudgetPreview).observe(page);
