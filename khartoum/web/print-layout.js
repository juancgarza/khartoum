"use strict";
// The interactive grid mounts only the current window. Plan pages in sheet
// coordinates and construct the DOM of one page at a time for the preview.
const printPapers={A4:[793,1122],Letter:[816,1056]};
const printLimit=100000;
function printPreferences(s){
  const p=s.print||{},wide=usedBounds(s).x>=5||s.charts||s.plots?.length;
  return {
    paper:p.paper==="Letter"?"Letter":"A4",
    orientation:["portrait","landscape"].includes(p.orientation)?p.orientation:wide?"landscape":"portrait",
    fit:["actual","width","page"].includes(p.fit)?p.fit:"width",
    grid:!!p.grid,headings:!!p.headings,repeat:p.repeat!==false,
    titles:p.titles!==false,charts:p.charts!==false
  };
}
function paperSize(opts){
  const [w,h]=printPapers[opts.paper]||printPapers.A4;
  const [width,height]=opts.orientation==="landscape"?[h,w]:[w,h];
  const margin=34,top=opts.titles?margin+42:margin;
  return {width,height,margin,top,insideW:width-margin*2,insideH:height-top-margin-(opts.titles?27:0)};
}
// Use the normal formula and conditional formatting accessors without
// changing the editor's selection, IronCalc settings, undo or value cache.
function printContext(index,fn){
  const old=book.index,cache=values;
  book.index=index;values=[];
  try{return fn(current())}
  finally{values=cache;book.index=old}
}
function printArea(s,selection){
  if(selection)return [...selection];
  let {x,y}=usedBounds(s);
  for(const [,,r,d] of s.merges||[]){x=Math.max(x,r);y=Math.max(y,d)}
  return [0,0,x,y];
}
function printAxis(ids,size,merges,vertical){
  const positions=[0],forbidden=new Set();
  for(const id of ids)positions.push(positions.at(-1)+size(id));
  for(const merge of merges){
    const left=lowerBound(ids,merge[vertical?1:0]),end=lowerBound(ids,merge[vertical?3:2]+1);
    for(let j=left+1;j<end;j++)forbidden.add(j);
  }
  // A page break is legal only between complete merged regions.
  function slices(max,repeat=false){
    const ranges=[];
    let start=0;
    const first=repeat&&!forbidden.has(1)?positions[1]:0;
    while(start<ids.length){
      const extra=start&&first?first:0;
      let end=start,limit=positions[start]+max-extra+.001;
      while(end<ids.length&&positions[end+1]<=limit)end++;
      while(end>start&&forbidden.has(end))end--;
      if(end<=start)throw Error("A cell or merged group is too large. Choose Fit sheet to one page or reduce its size.");
      const subset=ids.slice(start,end);
      if(extra)subset.unshift(ids[0]);
      ranges.push({ids:subset,size:positions[end]-positions[start]+extra,repeated:!!extra});
      start=end;
      if(ranges.length>200)throw Error("Choose a smaller area or fit more rows on each page.");
    }
    return ranges;
  }
  return {ids,size,slices,total:positions.at(-1)};
}
function planPrintSheet(index,selection,pref,paper){
  return printContext(index,s=>{
    const area=printArea(s,selection),[l,t,r,d]=area;
    if((r-l+1)*(d-t+1)>blockLimit)throw Error(s.name+" spans over 250,000 cells. Select a smaller area to print.");
    safeArea(...area);
    const hiddenX=new Set(s.hiddenCols),hiddenY=new Set(s.hiddenRows),filtered=computeVisibleRows();
    const xs=seq(r-l+1).map(i=>i+l).filter(x=>!hiddenX.has(x));
    const ys=(filtered?filtered.filter(y=>y>=t&&y<=d):seq(d-t+1).map(i=>t+i)).filter(y=>!hiddenY.has(y));
    if(!xs.length||!ys.length)return [];
    if(xs.length*ys.length>printLimit)throw Error("Choose up to 100,000 visible cells for a print job.");
    const widths=excelWidths({s,i:index}),width=x=>widths[x]??(x?126:160);
    const axis=new GridAxis(maxCols,126,widths,s.hiddenCols,null,0,paper.insideW,0,14000000);
    const defaultHeight=27;
    const heights=autoRowHeights(s,defaultHeight,axis),height=y=>heights[y]||defaultHeight;
    const merges=(s.merges||[]).filter(([a,b,c,e])=>a<=r&&c>=l&&b<=d&&e>=t);
    const X=printAxis(xs,width,merges,false),Y=printAxis(ys,height,merges,true);
    const labelW=pref.headings?Math.max(37,String(ys.at(-1)+1).length*8+14):0,labelH=pref.headings?24:0;
    const plots=!pref.charts||selection?[]:[...(s.charts?budgetPlotDefinitions():[]),...(s.hidePlots?[]:s.plots||[])];
    const columns=paper.insideW>=860?2:1,plotGap=14;
    const chartLines=[];
    for(let i=0;i<plots.length;i+=columns){
      const charts=plots.slice(i,i+columns);
      const width=(paper.insideW-(charts.length-1)*plotGap)/charts.length;
      const height=Math.round(Math.min(charts.length>1?282:338,width*.53));
      chartLines.push({charts,width,height});
    }
    const chartCost=chartLines.reduce((n,c)=>n+c.height+plotGap,0);
    let scale=pref.fit==="actual"?1:Math.min(1,paper.insideW/(X.total+labelW));
    if(pref.fit==="page"){
      const reserve=chartCost<paper.insideH*.7?chartCost:0;
      scale=Math.min(scale,(paper.insideH-reserve)/(Y.total+labelH));
    }
    if(scale<.12)throw Error("This layout shrinks text below 12%. Select fewer cells or use another scaling option.");
    const across=X.slices(paper.insideW/scale-labelW);
    const down=Y.slices(paper.insideH/scale-labelH,pref.repeat);
    if(across.length*down.length>200)throw Error("Over 200 pages. Choose a smaller range or use scaling.");
    const pages=[];
    const common={index,area,sheetName:s.name,width,height,merges,labelW,labelH,scale,
      hidden:y=>hiddenY.has(y)||!!filtered&&filtered[lowerBound(filtered,y)]!==y};
    for(const y of down)for(const x of across){
      if(x.ids.length*y.ids.length>12000)throw Error("Over 12,000 cells on one page. Choose another scaling option.");
      pages.push({...common,x,y,used:(y.size+labelH)*scale,plots:[]});
    }
    let leaf=across.length===1?pages.at(-1):null;
    for(const line of chartLines){
      if(!leaf||leaf.used+plotGap+line.height>paper.insideH+.01){
        leaf={...common,x:null,y:null,used:0,plots:[]};pages.push(leaf);
      }
      if(leaf.used)leaf.used+=plotGap;
      leaf.plots.push({...line,top:leaf.used,gap:plotGap});
      leaf.used+=line.height;
    }
    return pages;
  });
}
function printPlan(scope,pref,selection=rect()){
  const paper=paperSize(pref),pages=[];
  let count=0;
  for(const [i,s] of book.sheets.entries()){
    if(scope==="all"?s.hidden:i!==book.index)continue;
    const part=planPrintSheet(i,scope==="selection"?selection:null,pref,paper);
    pages.push(...part);
    for(const p of part)if(p.x)count+=p.x.ids.length*p.y.ids.length;
    if(pages.length>200||count>printLimit)throw Error("Choose up to 200 pages and 100,000 cells, including repeated rows.");
  }
  if(!pages.length)throw Error("There are no visible cells to print in this area.");
  return {pages,paper,pref,count};
}
function pageLabel(part){
  if(!part.x)return part.sheetName+" · Charts";
  const x=part.x.ids,y=part.y.ids;
  const start=part.y.repeated?y[1]:y[0];
  return part.sheetName+" · "+selectionAddress([x[0],start,x.at(-1),y.at(-1)]);
}
function printTable(leaf,part,paper,pref){
  const {x,y,labelW,labelH,scale,merges}=part;
  const table=element("div","paper-table"+(pref.grid?" ruled":""));
  const allX=x.ids,allY=y.ids;
  table.style.cssText="top:"+paper.top+"px;left:"+paper.margin+"px;transform:scale("+scale+");width:"+(x.size+labelW)+"px;height:"+(y.size+labelH)+"px";
  const xs=[labelW],ys=[labelH],coverage=new Set(),merged=new Map();
  for(const id of allX)xs.push(xs.at(-1)+part.width(id));
  for(const id of allY)ys.push(ys.at(-1)+part.height(id));
  for(const [l,t,r,d] of merges){
    const x1=lowerBound(allX,l),x2=lowerBound(allX,r+1);
    const y1=lowerBound(allY,t),y2=lowerBound(allY,d+1);
    if(x1===x2||y1===y2)continue;
    // Never expose an anchor outside the requested range or in a hidden row.
    if(allX[x1]!==l||allY[y1]!==t)continue;
    merged.set(y1*allX.length+x1,[x2,y2]);
    for(let j=y1;j<y2;j++)for(let i=x1;i<x2;i++)if(j!==y1||i!==x1)coverage.add(j*allX.length+i);
  }
  function place(el,left,top,w,h){
    Object.assign(el.style,{left:left+"px",top:top+"px",width:w+"px",height:h+"px"});
    table.append(el);
  }
  if(pref.headings){
    place(element("div","paper-label",""),0,0,labelW,labelH);
    for(const [i,c] of allX.entries())place(element("div","paper-label",col(c)),xs[i],0,part.width(c),labelH);
    for(const [j,r] of allY.entries())place(element("div","paper-label",String(r+1)),0,ys[j],labelW,part.height(r));
  }
  for(const [j,r] of allY.entries())for(const [i,c] of allX.entries()){
    const id=j*allX.length+i;
    if(coverage.has(id))continue;
    const end=merged.get(id),w=xs[end?.[0]??i+1]-xs[i],h=ys[end?.[1]??j+1]-ys[j];
    const cell=element("div");
    paint(cell,c,r,true);
    cell.classList.add("paper-cell");
    cell.removeAttribute("title");
    cell.querySelector(".dropdown")?.remove();
    const input=cell.querySelector("input");
    if(input)input.replaceWith(element("b","paper-check",input.checked?"☑":"☐"));
    place(cell,xs[i],ys[j],w,h);
  }
  leaf.append(table);
}
function renderPaper(plan,pageIndex){
  const {paper,pages,pref}=plan,part=pages[pageIndex];
  const leaf=element("section","paper-page");
  leaf.style.width=paper.width+"px";leaf.style.height=paper.height+"px";
  if(pref.titles){
    const head=group(element("b","",part.sheetName),flexSpace(),element("span","",book.name));
    const foot=group(element("span","",pageLabel(part)),flexSpace(),element("span","",(pageIndex+1)+" / "+pages.length));
    head.className="row paper-head";foot.className="row paper-foot";leaf.append(head,foot);
  }
  printContext(part.index,s=>{
    if(part.x)printTable(leaf,part,paper,pref);
    for(const row of part.plots)for(const [i,plot] of row.charts.entries()){
      const graphic=plotSVG(plot,plotData(s,plot,false,part.hidden),Math.floor(row.width),row.height);
      Object.assign(graphic.style,{position:"absolute",left:(paper.margin+i*(row.width+row.gap))+"px",
        top:(paper.top+row.top)+"px",width:row.width+"px",height:row.height+"px"});
      leaf.append(graphic);
    }
  });
  return leaf;
}
