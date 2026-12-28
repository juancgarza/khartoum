"use strict";
function sqlEditor(){
  const root=element("div","sql-editor"),field=textInput("SQL statement","","textarea"),numbers=element("pre","sql-lines"),ink=element("pre","sql-ink");
  field.spellcheck=false;
  ink.setAttribute("aria-hidden","true");numbers.setAttribute("aria-hidden","true");
  const scroll=()=>{
    numbers.style.transform="translateY("+(-field.scrollTop)+"px)";
    ink.style.transform="translate("+(-field.scrollLeft)+"px,"+(-field.scrollTop)+"px)";
  };
  const draw=()=>{
    const src=field.value,parts=src.split(/(@\{(?:'(?:''|[^'])*'!)?[^}\n]*\}|--[^\n]*|\/\*[\s\S]*?\*\/|'(?:''|[^'])*'|"(?:""|[^"])*"|\b(?:select|from|where|having|between|like|limit|offset|group|order|by|asc|desc|as|with|and|is|or|not|in|null|inner|left|right|outer|join|on|create|insert|into|delete|update|table|index|view|drop|alter|values|set|distinct|union|all|case|when|then|else|end)\b|\b(?:avg|count|round|sum|min|max|total|length|strftime|coalesce)\b|\b\d+(?:\.\d+)?\b)/ig);
    numbers.textContent=seq(src.split("\n").length).map(i=>i+1).join("\n");
    ink.replaceChildren();
    for(let i=0;i<parts.length;i++){
      const t=parts[i];if(!t)continue;
      if(i%2===0)ink.append(t);
      else ink.append(element("span",t.startsWith("@{")?"sql-parameter":/^--|^\/\*/.test(t)?"comment":/^['"]/.test(t)?"quoted":/^\d/.test(t)?"literal":"keyword",t));
    }
    scroll();
  };
  // Wrap long SQL on phones. The syntax overlay needs to share the text
  // area's width even when a platform scrollbar consumes part of it.
  function align(){
    const compact=root.clientWidth>0&&root.clientWidth<540;
    root.classList.toggle("sql-wrap",compact);
    ink.style.width=compact?field.clientWidth+"px":"";
    scroll();
  }
  const size=new ResizeObserver(align);
  size.observe(field);
  field.oninput=draw;field.onscroll=scroll;
  root.append(numbers,ink,field);
  return {root,field,set(text){field.value=text;draw()}};
}
function resultCSV(result){
  return [result.columns,...result.rows].map(row=>row.map(v=>{
    let text=v==null?"":sqlDisplay(v);
    if(typeof v==="string"&&/^[=\-+@\t\r]/.test(text))text="'"+text;
    return /[",\r\n]/.test(text)?'"'+text.replaceAll('"','""')+'"':text;
  }).join(",")).join("\r\n")+"\r\n";
}
function resultTable(data,{limit=100,pick=null}={}){
  let order=data.rows.slice(),sort=-1,dir=1,start=0;
  const root=element("div","result-set"),wrap=element("div","result-scroll"),table=element("table","sql-table");
  const head=table.createTHead().insertRow(),body=table.createTBody();
  wrap.append(table);root.append(wrap);
  const first=element("span","pager-text");
  const back=button("Previous rows","ChevronLeft",()=>{start=Math.max(0,start-limit);paint()});
  const next=button("Next rows","ChevronRight",()=>{start+=limit;paint()});
  const pager=group(flexSpace(),first,back,next);pager.classList.add("result-pager");
  if(order.length>limit)root.append(pager);
  const labels=data.columns.map((name,i)=>{
    const th=element("th");
    const label=action(name,()=>{
      dir=sort===i?-dir:1;sort=i;
      order.sort((a,b)=>{
        const x=a[i],y=b[i];
        if(x==null||y==null)return x==null?y==null?0:1:-1;
        return dir*(typeof x==="number"&&typeof y==="number"?x-y:sqlDisplay(x).localeCompare(sqlDisplay(y),undefined,{numeric:true}));
      });
      start=0;paint()
    });
    const arrow=element("span");label.append(arrow);th.append(label);head.append(th);return arrow;
  });
  function paint(){
    body.replaceChildren();wrap.scrollTop=0;
    labels.forEach((tag,i)=>tag.textContent=i===sort?dir===1?"↑":"↓":"");
    for(const row of order.slice(start,start+limit)){
      const tr=body.insertRow();
      if(pick){tr.onclick=()=>pick(row);tr.tabIndex=0;tr.onkeydown=e=>{if(e.key==="Enter")pick(row)}}
      for(const value of row){
        const cell=tr.insertCell(),text=sqlDisplay(value);
        cell.textContent=text.length>500?text.slice(0,500)+"…":text;
        if(text.length>30)cell.title=text.slice(0,2048);
        if(value==null)cell.className="null";
        if(typeof value==="number")cell.className="number";
      }
    }
    if(!order.length){
      const td=body.insertRow().insertCell();td.colSpan=Math.max(1,data.columns.length);td.className="empty";td.textContent="No matching rows";
    }
    first.textContent=(start+1)+"–"+Math.min(start+limit,order.length)+" of "+order.length.toLocaleString();
    next.disabled=start+limit>=order.length;back.disabled=!start;
  }
  paint();return root;
}

function sqlPlot(data){
  const columns=seq(data.columns.length),num=columns.filter(x=>data.rows.some(row=>typeof row[x]==="number"));
  if(!num.length||data.columns.length<2||!data.rows.length||data.rows.length>4096)return null;
  const metric=num.at(-1),label=columns.find(x=>x!==metric&&!num.includes(x))??columns.find(x=>x!==metric);
  const root=element("div","studio-chart"),chart=element("div","studio-chart-canvas");
  const values=col=>[col,data.columns[col]];
  const dim=selectInput("Labels",columns.map(values),label),measure=selectInput("Values",num.map(values),metric),kind=selectInput("Chart type",plotKinds.filter(([k])=>["line","area","column","bar","pie","doughnut"].includes(k)&&(!isRoundPlot(k)||data.rows.length<=100)),"column");
  const controls=group(kind,element("span","","Labels"),dim,element("span","","Values"),measure);
  controls.classList.add("studio-plot-options");
  root.append(controls,chart);
  function settings(){
    if(dim.value===measure.value)throw Error("Pick different columns for labels and values.");
    return {...defaultPlot,header:true,category:true,legend:false,title:data.columns[+measure.value].slice(0,250),
      x:0,y:0,l:0,t:0,r:data.columns.length-1,d:data.rows.length,fields:[+dim.value,+measure.value],kind:kind.value};
  }
  function render(){
    try{
      const p=settings(),colors=palettes.Stable;
      const categories=data.rows.map(row=>sqlDisplay(row[p.fields[0]]));
      const series=[{name:p.title,color:colors[0],data:data.rows.map(row=>typeof row[p.fields[1]]==="number"?row[p.fields[1]]:null)}];
      const graph=plotSVG(p,{colors,categories,series,xData:categories.map((_,i)=>i+1)},Math.max(350,chart.clientWidth||690),Math.max(200,chart.clientHeight||260));
      graph.setAttribute("width","100%");graph.setAttribute("height","100%");
      chart.replaceChildren(graph)
    }catch(e){chart.textContent=e.message}
  }
  for(const el of [dim,measure,kind])el.onchange=render;
  return {root,settings,render};
}
