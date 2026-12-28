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
    titles:p.titles!==false,charts:p.charts!==false,
    ...(["sheet","below"].includes(p.chartLayout)?{chartLayout:p.chartLayout}:{})
  };
}
function paperSize(opts,page={}){
  const [w,h]=printPapers[opts.paper]||printPapers.A4;
  const [width,height]=opts.orientation==="landscape"?[h,w]:[w,h];
  const m=page.margins,custom=pageFields.some(k=>page.headers?.[k]);
  const margin=m?96*m.left:34,right=m?96*m.right:34,header=m?96*m.header:19,footer=m?96*m.footer:19;
  let top=m?96*m.top:34,bottom=m?96*m.bottom:34;
  if(opts.titles){
    top=Math.max(top,custom?header+20:76);
    bottom=Math.max(bottom,custom?footer+20:61);
  }
  const insideW=width-margin-right,insideH=height-top-bottom;
  if(insideW<48||insideH<48)throw Error("The margins leave too little space. Choose smaller margins.");
  return {width,height,margin,right,header,footer,top,bottom,insideW,insideH};
}
// Use the normal formula and conditional formatting accessors without
// changing the editor's selection, undo or value cache.
function printContext(index,fn){
  const old=book.index,cache=values;
  book.index=index;values=[];
  try{return fn(current())}
  finally{values=cache;book.index=old}
}
function printArea(s,selection,plots=[]){
  if(selection){
    const [l,t,r,d]=selection;
    // A whole-row or whole-column print area follows the used part of the
    // other axis. Keep its original full reference in the workbook.
    if((!l&&r===maxCols-1)||(!t&&d===maxRows-1)){
      const [,,endX,endY]=printArea(s,null,plots);
      return [l,t,!l&&r===maxCols-1?endX:r,!t&&d===maxRows-1?endY:d];
    }
    return [...selection];
  }
  let {x,y}=usedBounds(s);
  for(const pic of [...(s.drawings||[]),...(s.shapes||[]),...(s.controls||[]),...(s.slicers||[])]){
    if(pic.print===false||pic.hidden)continue;
    const [r,d]=pictureExtent(s,pic);x=Math.max(x,r);y=Math.max(y,d);
  }
  for(const plot of plots){
    const [r,d]=pictureExtent(s,{dx:4,dy:4,...plot});x=Math.max(x,r);y=Math.max(y,d);
  }
  for(const [,,r,d] of s.merges||[]){x=Math.max(x,r);y=Math.max(y,d)}
  return [0,0,x,y];
}
function printAxis(ids,size,merges,vertical,titles,breaks){
  const positions=[0],forbidden=new Set(),forced=new Set();
  for(const id of ids)positions.push(positions.at(-1)+size(id));
  for(const merge of merges){
    const left=lowerBound(ids,merge[vertical?1:0]),end=lowerBound(ids,merge[vertical?3:2]+1);
    for(let j=left+1;j<end;j++)forbidden.add(j);
  }
  for(const id of breaks||[]){
    const split=lowerBound(ids,id);
    if(split>0&&split<ids.length&&!forbidden.has(split))forced.add(split);
  }
  // Keep a multi-row or multi-column title together. Never duplicate a title
  // already present on this page, even if a filter has hidden part of it.
  if(titles?.length>1){
    const a=lowerBound(ids,titles[0]),b=lowerBound(ids,titles.at(-1)+1);
    for(let i=a+1;i<b;i++){forbidden.add(i);forced.delete(i)}
  }
  const before=start=>(titles||[]).filter(id=>id<ids[start]);
  const extraSize=prefix=>prefix.reduce((total,id)=>total+size(id),0);
  function slices(max,repeat=false){
    const ranges=[];
    let start=0;
    while(start<ids.length){
      const prefix=titles?before(start):start&&repeat&&!forbidden.has(1)?[ids[0]]:[];
      const extra=extraSize(prefix);
      let end=start,limit=positions[start]+max-extra+.001;
      while(end<ids.length&&positions[end+1]<=limit){
        end++;
        if(forced.has(end))break;
      }
      while(end>start&&forbidden.has(end))end--;
      if(end<=start)throw Error("A cell, repeated title or merged group is too large. Choose Fit sheet to one page or reduce its size.");
      const subset=prefix.concat(ids.slice(start,end));
      ranges.push({ids:subset,size:positions[end]-positions[start]+extra,repeated:prefix.length,
        offset:positions[start],prefix:extra});
      start=end;
      if(ranges.length>200)throw Error("Choose a smaller area or fit more rows on each page.");
    }
    return ranges;
  }
  function span(first,end,repeat){
    const i=lowerBound(ids,first),j=lowerBound(ids,end);
    if(j<=i||j>=ids.length||forbidden.has(j))return null;
    const prefix=titles?before(i):i&&repeat&&!forbidden.has(1)?[ids[0]]:[];
    return positions[j]-positions[i]+extraSize(prefix);
  }
  function point(id){
    const i=lowerBound(ids,id);
    return ids[i]===id?positions[i]:null;
  }
  return {ids,size,slices,span,point,total:positions.at(-1)+extraSize(before(0))};
}
function planPrintSheet(index,selection,pref,paper,partial=false){
  return printContext(index,s=>{
    if(s.chartSheet){
      if(!pref.charts)return [];
      if(partial)throw Error('Print the whole chart sheet or choose a worksheet range.');
      return [{index,sheetName:s.name,plots:[{width:paper.insideW,height:paper.insideH,top:0,gap:0,
        charts:[s.plots[0]]}],used:paper.insideH}];
    }
    // Selection printing stays cell-only. A saved print area, on the other
    // hand, includes printable drawings anchored inside the area.
    const enabled=pref.charts&&!partial;
    const budget=enabled&&s.charts?budgetPlotDefinitions():[];
    const charts=enabled&&!s.hidePlots?(s.plots||[]).filter(p=>!p.hidden&&p.print!==false):[];
    // The sample budget has a responsive pair of charts with no stored
    // anchors. Preserve its side-by-side report for automatic printing.
    const below=pref.chartLayout==="below",fixBudget=pref.chartLayout==="sheet"||!!selection;
    const anchored=below?[]:fixBudget?[...budget,...charts]:charts;
    const page=s.page||{},area=printArea(s,selection,anchored),[l,t,r,d]=area;
    if((r-l+1)*(d-t+1)>blockLimit)throw Error(s.name+" spans over 250,000 cells. Select a smaller area to print.");
    safeArea(...area);
    const hiddenX=new Set(hiddenAxis(s,'x')),hiddenY=new Set(hiddenGridRows(s,index)),filtered=computeVisibleRows();
    const shownY=y=>!hiddenY.has(y)&&(!filtered||filtered[lowerBound(filtered,y)]===y);
    const xs=seq(r-l+1).map(i=>i+l).filter(x=>!hiddenX.has(x));
    const ys=(filtered?filtered.filter(y=>y>=t&&y<=d):seq(d-t+1).map(i=>t+i)).filter(y=>!hiddenY.has(y));
    if(!xs.length||!ys.length)return [];
    if(xs.length*ys.length>printLimit)throw Error("Choose up to 100,000 visible cells for a print job.");
    const widths=excelWidths({s,i:index}),width=x=>widths[x]??(x?126:160);
    const axis=new GridAxis(maxCols,126,widths,hiddenX,null,0,paper.insideW,0,14000000);
    const defaultHeight=27;
    const heights=autoRowHeights(s,defaultHeight,axis),height=y=>heights[y]||defaultHeight;
    const merges=s.merges||[];
    function repeated(range,visible){
      if(!range||partial||!pref.repeat)return null;
      const count=range[1]-range[0]+1;
      if(count>12000)throw Error("Select fewer repeated rows or columns.");
      return seq(count).map(i=>i+range[0]).filter(visible);
    }
    const X=printAxis(xs,width,merges,false,repeated(page.columns,x=>!hiddenX.has(x)),pref.fit==='actual'&&page.colBreaks);
    const Y=printAxis(ys,height,merges,true,repeated(page.rows,shownY),pref.fit!=='page'&&page.rowBreaks);
    const labelW=pref.headings?Math.max(37,String(ys.at(-1)+1).length*8+14):0,labelH=pref.headings?24:0;
    const inline=[];
    for(const plot of anchored){
      const left=X.point(plot.x),top=Y.point(plot.y);
      if(left!=null&&top!=null)inline.push({plot,left:left+(plot.dx??4),top:top+(plot.dy??4)});
    }
    const report=below?[...budget,...charts].filter(p=>!selection||X.point(p.x)!=null&&Y.point(p.y)!=null)
      :fixBudget?[]:budget;
    const columns=paper.insideW>=860?2:1,plotGap=14;
    const chartLines=[];
    for(let i=0;i<report.length;i+=columns){
      const charts=report.slice(i,i+columns);
      const width=(paper.insideW-(charts.length-1)*plotGap)/charts.length;
      const height=Math.round(Math.min(charts.length>1?282:338,width*.53));
      chartLines.push({charts,width,height});
    }
    const chartCost=chartLines.reduce((n,c)=>n+c.height+plotGap,0);
    let scale=pref.fit==="actual"?(page.scale||100)/100:Math.min(1,paper.insideW/(X.total+labelW));
    if(pref.fit==="page"){
      const reserve=chartCost<paper.insideH*.7?chartCost:0;
      scale=Math.min(scale,(paper.insideH-reserve)/(Y.total+labelH));
    }
    if(scale<.12&&pref.fit!=="actual")throw Error("This layout shrinks text below 12%. Select fewer cells or use another scaling option.");
    const across=X.slices(paper.insideW/scale-labelW);
    const down=Y.slices(paper.insideH/scale-labelH,pref.repeat&&!page.columns&&!page.rows);
    if(across.length*down.length>200)throw Error("Over 200 pages. Choose a smaller range or use scaling.");
    const pages=[];
    const common={index,area,sheetName:s.name,width,height,merges,labelW,labelH,scale,inline,axes:{x:X,y:Y},
      hidden:y=>hiddenY.has(y)||!!filtered&&filtered[lowerBound(filtered,y)]!==y};
    const order=page.order||(page.rowBreaks||page.colBreaks?'downThenOver':'overThenDown');
    const pairs=order==='downThenOver'?across.flatMap(x=>down.map(y=>[x,y])):down.flatMap(y=>across.map(x=>[x,y]));
    for(const [x,y] of pairs){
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
    if(scope==="all"?s.hidden:scope==="group"?!groupedSheets().includes(i):i!==book.index)continue;
    const first=pages.length,layout=paperSize(pref,s.page);
    const areas=scope==='selection'?[selection]:scope!=='ignore'&&s.page?.areas?.length?s.page.areas:[null];
    for(const [areaIndex,area] of areas.entries()){
      const part=planPrintSheet(i,area,pref,layout,scope==='selection');
      for(const p of part){
        pages.push(Object.assign(p,{paper:layout,first,areaIndex}));
        if(p.x)count+=p.x.ids.length*p.y.ids.length;
      }
      if(pages.length>200||count>printLimit)throw Error("Choose up to 200 pages and 100,000 cells, including repeated titles.");
    }
  }
  if(!pages.length)throw Error("There are no visible cells to print in this area.");
  return {pages,paper,pref,count,date:new Date()};
}
function pageLabel(part){
  if(!part.x)return part.sheetName+" · Charts";
  const x=part.x.ids,y=part.y.ids;
  const start=y[part.y.repeated];
  return part.sheetName+" · "+selectionAddress([x[part.x.repeated],start,x.at(-1),y.at(-1)]);
}
function printTable(leaf,part,paper,pref){
  const {x,y,labelW,labelH,scale,merges}=part;
  const table=element("div","paper-table"+(pref.grid?" ruled":""));
  const allX=x.ids,allY=y.ids;
  const left=paper.margin+(current().page?.horizontalCentered?(paper.insideW-(x.size+labelW)*scale)/2:0);
  table.style.cssText="top:"+paper.top+"px;left:"+left+"px;transform:scale("+scale+");width:"+(x.size+labelW)+"px;height:"+(y.size+labelH)+"px";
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
  const cells=[];
  prepareRuleWindow(model,book.index,allX,allY);
  for(const [j,r] of allY.entries())for(const [i,c] of allX.entries()){
    const id=j*allX.length+i;
    if(coverage.has(id))continue;
    const end=merged.get(id),w=xs[end?.[0]??i+1]-xs[i],h=ys[end?.[1]??j+1]-ys[j];
    const cell=element("div");
    paint(cell,c,r,{w,h});
    cells[id]=cell;
    if(end)cell.classList.add("merged");
    cell.classList.add("paper-cell");
    cell.removeAttribute("title");
    cell.querySelector(".dropdown")?.remove();
    const input=cell.querySelector("input");
    if(input)input.replaceWith(element("b","paper-check",input.checked?"☑":"☐"));
    place(cell,xs[i],ys[j],w,h);
  }
  for(const [j,r] of allY.entries())spreadLabels(current(),r,allX,i=>cells[j*allX.length+i],part.width,0,true);
  for(const p of current().drawings||[]){
    const i=allX.indexOf(p.x),j=allY.indexOf(p.y);
    if(i<0||j<0||p.hidden||p.print===false)continue;
    const img=drawingImage(p);img.style.position='absolute';
    place(img,xs[i]+p.dx,ys[j]+p.dy,p.width,p.height);
  }
  // Crop a crossing chart in sheet coordinates. Repeated titles take up
  // paper space but do not advance the origin for the next part of a chart.
  for(const {plot,left,top} of part.inline){
    const px=left-x.offset,py=top-y.offset;
    const w=x.size-x.prefix,h=y.size-y.prefix;
    if(px>=w||py>=h||px+plot.width<=0||py+plot.height<=0)continue;
    const clip=element('div','paper-plot');
    const graphic=plotSVG(plot,plotData(current(),plot,false,part.hidden));
    Object.assign(graphic.style,{position:'absolute',left:px+'px',top:py+'px',
      width:plot.width+'px',height:plot.height+'px'});
    clip.append(graphic);
    place(clip,labelW+x.prefix,labelH+y.prefix,w,h);
  }
  for(const [k,p] of (current().shapes||[]).entries()){
    const i=allX.indexOf(p.x),j=allY.indexOf(p.y);
    if(i<0||j<0||p.print===false||p.hidden)continue;
    place(renderShape(p,k,true),xs[i]+p.dx,ys[j]+p.dy,p.width,p.height);
  }
  const budget={remaining:50000};
  for(const [k,p] of (current().controls||[]).entries()){
    const i=allX.indexOf(p.x),j=allY.indexOf(p.y);
    if(i<0||j<0||p.print===false)continue;
    place(renderControl(p,k,true,budget),xs[i]+p.dx,ys[j]+p.dy,p.width,p.height);
  }
  for(const [k,p] of (current().slicers||[]).entries()){
    const i=allX.indexOf(p.x),j=allY.indexOf(p.y);
    if(i<0||j<0)continue;
    const frame=renderSlicer(p,k,true);
    place(frame,xs[i]+p.dx,ys[j]+p.dy,p.width,p.height);
  }
  leaf.append(table);
}
function renderPaper(plan,pageIndex){
  const {pages,pref}=plan,part=pages[pageIndex],paper=part.paper;
  const leaf=element("section","paper-page");
  leaf.style.width=paper.width+"px";leaf.style.height=paper.height+"px";
  if(pref.titles)pageCaptions(leaf,part,plan,pageIndex);
  printContext(part.index,s=>{
    const layout=s.page?.verticalCentered?{...paper,top:paper.top+(paper.insideH-part.used)/2}:paper;
    if(part.x)printTable(leaf,part,layout,pref);
    for(const row of part.plots)for(const [i,plot] of row.charts.entries()){
      const graphic=plotSVG(plot,plotData(s,plot,false,part.hidden),Math.floor(row.width),row.height);
      Object.assign(graphic.style,{position:"absolute",left:(paper.margin+i*(row.width+row.gap))+"px",
        top:(layout.top+row.top)+"px",width:row.width+"px",height:row.height+"px"});
      leaf.append(graphic);
    }
  });
  return leaf;
}
