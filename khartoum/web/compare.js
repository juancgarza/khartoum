"use strict";
// Cell inputs and calculated text have different meanings. Compare two
// workbooks as inputs, and a CSV export against worksheet values. Reopening
// the baseline in the live model would invalidate undo and run recalculation.
const comparisonFile=name=>officeFile(name)||/\.(khartoum|html|csv|tsv)$/i.test(name);
async function comparisonSource(name,bytes,label=name){
  if(bytes.length>64*1024*1024)throw Error("Choose a file up to 64 MiB.");
  if(!comparisonFile(name))throw Error("Choose a workbook, CSV or TSV file.");
  const decode=()=>new TextDecoder("utf-8",{fatal:true}).decode(bytes);
  if(/\.(csv|tsv)$/i.test(name)){
    if(bytes.length>16*1024*1024)throw Error("Choose a delimited file up to 16 MiB.");
    const rows=csvRows(decode(),/\.tsv$/i.test(name)?"\t":",",1000000);
    if(rows.length>maxRows||rows.some(row=>row.length>maxCols))throw Error("File exceeds the worksheet dimensions.");
    return {label,table:sheet(name.slice(0,-4),rows)};
  }
  const file=officeFile(name)?await openOfficeFile(name,bytes):
    /\.html$/i.test(name)?openPortableFile(decode()):JSON.parse(decode());
  const result=comparisonBook(label,file);
  // A native snapshot omits original Excel result caches. Keep the selected
  // file bytes in this dialog so strict evidence can survive the handoff.
  if(/\.(xlsx|khartoum)$/i.test(name))result.file=new File([bytes],name);
  return result;
}
function comparisonBook(label,data){
  return {label,workbook:validateWorkbook(decodeBook(data))};
}
function chooseComparison(){
  const input=$("upload");
  input.accept=workbookPicker+",.csv,.tsv";input.value="";
  input.onchange=async()=>{
    const f=input.files[0];if(!f)return;
    try{
      if(f.size>64*1024*1024)throw Error("Choose a file up to 64 MiB.");
      compareCells(await comparisonSource(f.name,new Uint8Array(await f.arrayBuffer())));
    }catch(e){notice(e.message||"Could not compare files.")}
  };
  input.click();
}
function diffCells(before,after,target){
  const result=[],empty=[],visible=s=>!s.hidden;
  let visits=0;
  function collect(name,oldRows,newRows,canJump){
    const saved=new Map(),start=result.length;
    function record(location,oldValue,newValue){
      if(oldValue===newValue)return;
      const x=location%maxCols,y=Math.floor(location/maxCols),cell=ref(x,y);
      const kind=oldValue===""?"Added":newValue===""?"Removed":"Edited";
      if(result.length>=100000)throw Error("Compare up to 100,000 changes at a time.");
      let delta=null;
      if(kind==="Edited"&&numeric(oldValue)&&numeric(newValue)&&oldValue.trim()&&newValue.trim()){
        const d=Number(newValue)-Number(oldValue);
        if(Number.isFinite(d)&&Math.max(Math.abs(+oldValue),Math.abs(+newValue))<=Number.MAX_SAFE_INTEGER)delta=Number(d.toPrecision(14));
      }
      result.push({name,cell,kind,oldValue,newValue,delta,canJump,location});
    }
    for(const [x,y,v] of oldRows){
      if(++visits>2000000)throw Error("Compare up to two million populated cells across both sources.");
      if(v!=="")saved.set(y*maxCols+x,v);
    }
    for(const [x,y,v] of newRows){
      if(++visits>2000000)throw Error("Compare up to two million populated cells across both sources.");
      const key=y*maxCols+x;
      record(key,saved.get(key)??"",v);
      saved.delete(key);
    }
    for(const [key,v] of saved)record(key,v,"");
    // Keep added and removed cells in address order on the same sheet.
    if(result.length-start>1&&saved.size){
      const chunk=result.splice(start).sort((a,b)=>a.location-b.location);
      for(const row of chunk)result.push(row);
    }
  }
  if(before.table){
    if(after&&!after.table)throw Error("Compare delimited files with other delimited files.");
    const right=after?.table||target;
    collect(right.name,entries(before.table),after?entries(right):calculated(right),!after);
  }else{
    if(after?.table)throw Error("Choose two workbooks to compare cell inputs.");
    const old=before.workbook.sheets.filter(visible),latest=(after?.workbook||book).sheets.filter(visible);
    const remaining=new Map(old.map(s=>[s.name.toLowerCase(),s]));
    for(const s of latest){
      const key=s.name.toLowerCase(),previous=remaining.get(key);
      collect(s.name,previous?entries(previous):empty,entries(s),!after);
      remaining.delete(key);
    }
    for(const s of remaining.values())collect(s.name,entries(s),empty,false);
  }
  return result;
}

function compareCells(before,after=null,parent=null,previewCSV=null){
  const isTable=!!before.table,chooseSheet=isTable&&!after;
  const tabs=book.sheets.filter(s=>!s.hidden);
  const preferred=chooseSheet&&tabs.find(s=>s.name.toLowerCase()===before.table.name.toLowerCase())||current();
  let changes=diffCells(before,after,preferred);
  const ui=panel("Compare cells",null);
  ui.dialog.classList.add("compare-dialog");
  ui.dialog.setAttribute("aria-label","Compare cells");
  const sides=element("div","compare-sides");
  function side(label,text){
    const box=element("div");
    const name=element("b","",text);name.title=text;
    box.append(element("small","",label),name);return box;
  }
  sides.append(side("Saved",before.label),iconSpan("ArrowRight"),side(after?"Latest":"Open workbook",after?.label||book.name));
  const scope=element("small","compare-scope",isTable?
    (after?"Stored values by cell address":"Calculated values by cell address, including totals"):
    "Values and formulas by tab name and address · Visible sheets only · Formatting excluded");
  const filter=element("div","compare-filters");
  const groupBy=selectInput(chooseSheet?"Compare to sheet":"Filter by sheet",
    chooseSheet?tabs.map(s=>s.name):[["","All sheets"],...new Set(changes.map(c=>c.name))],chooseSheet?preferred.name:"");
  groupBy.hidden=isTable&&!!after;
  const search=textInput("Filter changes","","search");search.spellcheck=false;
  const buttons=element("div","compare-kinds");
  let active="All",filtered=[],offset=0;
  const pageSize=80;
  for(const kind of ["All","Edited","Added","Removed"]){
    const btn=action(kind,()=>{active=kind;draw()},"compare-kind");
    btn.dataset.kind=kind;btn.append(element("span"));buttons.append(btn);
  }
  filter.append(buttons,groupBy,search);
  const list=element("div","compare-list"),table=element("table","compare-table");
  const head=table.createTHead().insertRow(),rows=table.createTBody();
  for(const name of ["Address","Change","Saved",after?"Latest":"Current","Difference"])head.append(element("th","",name));
  const empty=element("div","compare-empty");
  list.append(table,empty);
  const size=element("span","compare-size");
  size.setAttribute("role","status");
  const back=action("",()=>{offset-=pageSize;paint()},"","ChevronLeft");
  const next=action("",()=>{offset+=pageSize;paint()},"","ChevronRight");
  for(const [btn,label] of [[back,"Previous changes"],[next,"Next changes"]]){
    btn.setAttribute("aria-label",label);btn.title=label;
  }
  function report(){
    return {columns:["Sheet","Address","Change","Saved",after?"Latest":"Current","Difference"],
      rows:filtered.map(c=>[c.name,c.cell,c.kind,c.oldValue,c.newValue,c.delta])};
  }
  const csv=previewCSV?
    action("View CSV",()=>previewCSV(resultCSV(report())),"outline","FileText"):
    action("Export CSV",()=>download("Changes.csv",resultCSV(report()),"text/csv;charset=utf-8"),"outline","Download");
  const addReport=action("Add to sheet",()=>{
    try{
      addQuerySheet(report(),null,"Changes");
      ui.dialog.close();parent?.close();
    }catch(e){ui.message.textContent=e.message}
  },"primary","Sheet");
  const pager=group(size,back,next);
  const records=!isTable&&!after&&!previewCSV?action('Compare records…',()=>{
    ui.dialog.close();parent?.close();
    agentWorkbench('versions',{versionBefore:before});
  },'outline','ArrowLeftRight'):null;
  const range=records?action('Compare a range…',()=>{
    ui.dialog.close();parent?.close();
    agentWorkbench('rangeCompare',{changeEarlier:before});
  },'outline','Grid2X2'):null;
  const explain=records&&auditSource(auditId())?action('Explain a change…',()=>{
    ui.dialog.close();parent?.close();
    agentWorkbench('changes',{changeEarlier:before});
  },'outline','ChartColumn'):null;
  ui.footer.replaceChildren(pager,flexSpace(),...[explain,range,records].filter(Boolean),csv,addReport);
  ui.content.append(sides,scope,filter,list);
  function draw(){
    const term=search.value.toLowerCase().trim();
    const counts={All:0,Edited:0,Added:0,Removed:0};
    filtered=changes.filter(c=>{
      if(!isTable&&groupBy.value&&groupBy.value!==c.name)return false;
      if(term&&![c.name+"!"+c.cell,c.oldValue,c.newValue].some(v=>v.toLowerCase().includes(term)))return false;
      counts.All++;counts[c.kind]++;
      return active==="All"||active===c.kind;
    });
    for(const btn of buttons.children){
      const name=btn.dataset.kind;
      btn.setAttribute("aria-pressed",String(active===name));
      btn.lastChild.textContent=counts[name].toLocaleString();
    }
    offset=0;paint();
  }
  function paint(){
    rows.replaceChildren();list.scrollTop=0;
    const end=Math.min(filtered.length,offset+pageSize);
    const n=filtered.length.toLocaleString();
    size.textContent=filtered.length>pageSize?(offset+1)+"–"+end+" of "+n:n+" "+(filtered.length===1?"change":"changes");
    back.hidden=next.hidden=filtered.length<=pageSize;
    back.disabled=!offset;next.disabled=end>=filtered.length;
    csv.disabled=!filtered.length;
    const tooMany=(filtered.length+1)*6>blockLimit;
    addReport.disabled=csv.disabled||tooMany;
    addReport.title=tooMany?"Narrow the filter to 41,665 changes or fewer.":"Add the filtered rows as a new sheet";
    empty.hidden=!!filtered.length;table.hidden=!filtered.length;
    empty.textContent=changes.length?"No changes match these filters.":isTable?"The values match.":"The visible sheets have matching cell inputs.";
    for(const c of filtered.slice(offset,end)){
      const row=rows.insertRow(),address=row.insertCell(),badge=row.insertCell();
      address.append(element("small","",c.name));
      const target=action(c.cell,()=>{
        if(!c.canJump)return;
        try{
          goTo("'"+c.name.replaceAll("'","''")+"'!"+c.cell);
          ui.dialog.close();parent?.close();
        }catch(e){ui.message.textContent=e.message}
      },"",c.canJump?"ArrowUpRight":"");
      target.disabled=!c.canJump;
      target.setAttribute("aria-label",c.canJump?"Go to "+c.name+"!"+c.cell:c.cell);
      target.title=c.canJump?"Go to "+c.name+"!"+c.cell:"Saved cell";
      address.append(target);
      row.dataset.kind=c.kind;
      badge.append(element("span","",c.kind));
      for(const [label,v] of [["Saved",c.oldValue],[after?"Latest":"Current",c.newValue]]){
        const text=row.insertCell();
        text.dataset.label=label;text.className="compare-value";
        if(v===""){text.append(element("small","","Empty"));continue}
        const value=element("span","",v);value.title=v;
        text.append(value);
        if(v.length>18||v.includes("\n")){
          const expand=action("Show",()=>{
            const full=text.classList.toggle("expanded");
            expand.textContent=full?"Less":"Show";expand.setAttribute("aria-expanded",String(full));
          });
          expand.setAttribute("aria-label","Expand "+label.toLowerCase()+" value for "+c.name+"!"+c.cell);
          expand.setAttribute("aria-expanded","false");
          text.append(expand);
        }
      }
      const diff=row.insertCell();diff.className="compare-diff";
      if(c.delta!=null)diff.textContent=(c.delta>0?"+":"")+c.delta;
    }
  }
  groupBy.onchange=()=>{
    try{
      if(chooseSheet)changes=diffCells(before,null,tabs.find(s=>s.name===groupBy.value));
      active="All";ui.message.textContent="";draw();
    }catch(e){
      changes=[];draw();ui.message.textContent=e.message;
    }
  };
  search.oninput=draw;
  ui.form.onsubmit=e=>e.preventDefault();
  draw();ui.open();
}
