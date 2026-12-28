"use strict";
// Sheet coordinates stay absolute. Only the mounted window has DOM nodes.
// An axis stores the offsets for custom sizes, not an entry per empty row.
const maxRows = 1048576, maxCols = 16384;
const gridState = {
  x:null, y:null, top:28, left:46, w:0, h:0, scale:1,
  columns:[], lines:[], byColumn:new Map(), byRow:new Map(),
  signature:'', frame:0, filters:null, sizes:null
};
function lowerBound(array, key) {
  let lo = 0, hi = array.length;
  while (lo < hi) {
    let mid = Math.floor((lo + hi) / 2);
    if (array[mid] < key) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}
class GridAxis {
  constructor(count, normal, sizes, hidden, filtered, freeze, viewport, heading, maxPixel) {
    this.count = count;
    this.normal = normal;
    this.heading = heading;
    this.viewport = viewport;
    this.filtered = filtered;
    this.overrides = new Map();
    this.keys = [];
    this.delta = [0];
    for (const [n, v] of Object.entries(sizes || {})) {
      if (+n >= 0 && +n < count && Number.isInteger(+n) && isFinite(v)) this.overrides.set(+n, +v);
    }
    for (const n of hidden || []) this.overrides.set(n,0);
    this.items = filtered ? filtered.length : count;
    let shift = 0;
    for(const k of Array.from(this.overrides.keys()).sort((a,b)=>a-b)){
      if(k<0 || k>=count)continue;
      let ix = this.ordinal(k);
      if(this.coordinate(ix)!==k)continue;
      this.keys.push(ix);
      shift+=this.overrides.get(k)-normal;
      this.delta.push(shift);
    }
    this.fixed = Math.min(freeze, count);
    this.fixed=Math.max(0,Math.min(this.fixed,100));
    while(this.fixed > 0 && this.start(this.fixed) > viewport - Math.min(60, (viewport-heading)/2))this.fixed--;
    this.leading = this.start(this.fixed);
    this.setViewport(viewport,maxPixel);
  }
  setViewport(viewport,maxPixel){
    this.viewport=viewport;
    this.logical = Math.max(this.start(this.count), viewport);
    // Native layout has a pixel limit. Compress the scrollbar only on very deep sheets.
    this.physical = Math.min(maxPixel, this.logical);
    this.ratio = (this.logical - viewport) / Math.max(1,this.physical - viewport) || 1;
    this.scroll = 0;
  }
  coordinate(index){return this.filtered ? this.filtered[index] : index;}
  ordinal(index){return this.filtered ? lowerBound(this.filtered,index) : index;}
  edge(index){
    return this.heading+index*this.normal+this.delta[lowerBound(this.keys,index)];
  }
  start(index){return this.edge(this.ordinal(index))}
  size(index){return this.overrides.get(index)??this.normal}
  hidden(index){
    if(!this.size(index))return true;
    return !!this.filtered && this.filtered[this.ordinal(index)]!==index;
  }
  indexAt(px){
    let lo=0,hi=this.items;
    while(lo<hi){
      const mid=Math.floor((lo+hi)/2);
      if(this.edge(mid+1)<=px)lo=mid+1;else hi=mid;
    }
    return lo;
  }
  visible(scroll, margin){
    this.scroll=scroll*this.ratio;
    const ids=[];
    for(let i=0;i<this.fixed;i++) if(!this.hidden(i))ids.push(i);
    const from=Math.max(this.ordinal(this.fixed),this.indexAt(this.scroll+this.leading)-margin);
    const to=Math.min(this.items,this.indexAt(this.scroll+this.viewport)+margin+1);
    for(let i=from;i<to;i++){
      const id=this.coordinate(i);
      if(this.size(id)>0)ids.push(id);
    }
    return ids;
  }
  screen(index){
    return Math.round(this.start(index)-(index<this.fixed?0:this.scroll));
  }
  reveal(index, pos, center=false){
    if(index<this.fixed)return pos;
    const start=this.start(index),end=start+this.size(index);
    const current=pos*this.ratio;
    if(center)return Math.max(0,(start-(this.viewport+this.leading-this.size(index))/2)/this.ratio);
    const pad=splitState?0:1;
    if(start<current+this.leading+pad)return Math.max(0,(start-this.leading-pad)/this.ratio);
    if(end>current+this.viewport-2)return Math.ceil((end-this.viewport+2)/this.ratio);
    return pos;
  }
  next(index,sign){
    if(!sign)return index;
    if(this.filtered){
      let i=this.ordinal(index);
      if(sign>0&&this.filtered[i]===index)i++;
      if(sign<0)i--;
      while(i>=0&&i<this.items){
        if(this.size(this.filtered[i]))return this.filtered[i];
        i+=sign;
      }
      return index;
    }
    let n=index+sign;
    while(n>=0&&n<this.count&&!this.size(n))n+=sign;
    return n<0?index:n>=this.count?(this.count===(this===gridState.x?maxCols:maxRows)?index:n):n;
  }
}

function columnIndex(td){return Number(td.dataset.x)}
function rowIndex(td){return Number(td.parentElement.dataset.y)}
function cell(x,y,g=gridState){
  const tr=g.byRow.get(y),i=g.byColumn.get(x);
  return tr&&i!==undefined ? tr.cells[i] : undefined;
}
function firstVisibleIndex(axis){
  return axis.coordinate(axis.indexAt(axis.scroll+axis.leading))??0;
}
function sheetWidths(s,first) {
  return {0:first,...s.widths};
}
function applyGridMetrics(){
  const g=gridState, s=current(),c=$('canvas');
  if(innerWidth>1000)$('publishSheet').before($('commands'));else $('tools').before($('commands'));
  const span=layoutSplitFrame(s)||view.clientWidth;
  const width=Math.max(935,Math.min(1400,span-94));
  const compact=span<640;
  const first=compact?144:Math.round(width*.175),cw=compact?90:Math.floor((width-first)/7);
  g.scale=zoom/100;
  c.style.zoom=g.scale;
  c.style.setProperty('--cw',cw+'px'); c.style.setProperty('--first',first+'px');
  const css=getComputedStyle(c);
  const rh=parseFloat(css.getPropertyValue('--rh'))||31;
  g.top=parseFloat(css.getPropertyValue('--head'))||28;
  g.left=rows>=100000?74:rows>=10000?58:46;
  outlineMetrics(g,s);
  const wide=14000000/g.scale;
  g.w=Math.max(1,Math.floor(view.clientWidth/g.scale));
  g.h=Math.max(1,Math.floor(view.clientHeight/g.scale));
  g.x=new GridAxis(cols,cw,sheetWidths(s,first),hiddenAxis(s,'x'),null,s.freezeCols||0,g.w,g.left,wide);
  const heights=autoRowHeights(s,rh);g.hasHeightAdjustments=Object.keys(heights).length>0||
    Object.values(s.styles).some(st=>st.rotation||st.wrap);
  g.y=new GridAxis(rows,rh,heights,hiddenGridRows(s,book.index),g.filters,s.freezeRows??(s.freeze?1:0),g.h,g.top,wide);
  c.style.width=g.x.physical+'px'; c.style.height=g.y.physical+'px';
  grid.style.width=g.w+'px';grid.style.height=g.h+'px';
  grid.setAttribute('aria-label',s.name+' worksheet'+(splitState?' · '+paneLabel(s.split.active)+' pane':''));
  grid.setAttribute('aria-colcount',maxCols+1);grid.setAttribute('aria-rowcount',maxRows+1);
  grid.classList.toggle('plain',!!s.hideGrid);
  $('scale').textContent=zoom+'%';
  g.signature='';
  if(splitState)measureSplitViews();
}
function resizeWindow(reset=false){
  const s=current(),g=gridState;
  const last=usedBounds(s);
  const objects=[...(s.drawings||[]),...(s.shapes||[]),...(s.controls||[]),...(s.slicers||[]),...(s.plots||[])];
  const endY=Math.max(400,last.y+32,a.y+12,b.y+12,...objects.map(p=>p.y+Math.ceil(p.height/20)+2));
  const endX=Math.max(32,last.x+6,a.x+3,b.x+3,...objects.map(p=>p.x+Math.ceil(p.width/60)+2));
  const anchors=s.split?[s.split.topLeft,s.split.bottomRight,...Object.values(s.split.cells)]:[];
  rows=Math.min(maxRows,Math.max(reset?0:rows,endY,...anchors.map(p=>p[1]+100)));
  cols=Math.min(maxCols,Math.max(reset?0:cols,endX,...anchors.map(p=>p[0]+40)));
  g.filters=computeVisibleRows();
  applyGridMetrics();
}
function computeVisibleRows(){
  const s=current();
  if(!sheetFilters(s).length||s.autoFilter)return null;
  const excluded=model.filteredRows[book.index];
  const result=[0];
  for(const row of dataRows(s))if(row>0&&!excluded.has(row))result.push(row);
  return result;
}
function showWindow(force=false){
  if(!gridState.x)return;
  if(splitState)return showSplitViews(force);
  renderGridWindow(gridState,grid,view,force);
}
function renderGridWindow(g,grid,view,force){
  const main=g===gridState;
  const sx=view.scrollLeft/g.scale,sy=view.scrollTop/g.scale;
  let xs=g.x.visible(sx,2),ys=g.y.visible(sy,6);
  if(!force&&g.signature){
    const covers=(axis,ids,map)=>{
      for(const i of ids)if(axis.screen(i)+axis.size(i)>axis.leading&&axis.screen(i)<axis.viewport&&!map.has(i))return false;
      return true;
    };
    if(covers(g.x,xs,g.byColumn))xs=g.columns;
    if(covers(g.y,ys,g.byRow))ys=g.lines;
  }
  // Keep a few explicit hidden rows near the origin for table accessibility.
  if(g.filters && ys[0]===0 && ys!==g.lines){
    for(let i=1;i<=Math.min(30,current().rows.length-1);i++)if(g.y.hidden(i)&&!ys.includes(i))ys.push(i);
    ys.sort((l,r)=>l-r);
  }
  let merges;[xs,ys,merges]=mergeWindow(xs,ys,g);
  const sig=xs.join(',')+'|'+ys.join(',');
  const newWindow=force||sig!==g.signature;
  if(newWindow){
    g.signature=sig;g.columns=xs;g.lines=ys;
    const xHeaders=xs.map(x=>'<th data-x="'+x+'" aria-colindex="'+(x+2)+'" scope="col">'+(book.r1c1?x+1:col(x))+'</th>').join('');
    const rowCells=xs.map(x=>'<td role="gridcell" data-x="'+x+'" aria-colindex="'+(x+2)+'"></td>').join('');
    grid.innerHTML='<thead><tr data-y="-1" aria-rowindex="1"><th data-x="-1" title="Select entire worksheet" ><span class="visually-hidden">Select entire worksheet</span></th>'+xHeaders+'</tr></thead><tbody>'+ys.map(y=>'<tr data-y="'+y+'" aria-rowindex="'+(y+2)+'"'+(g.y.hidden(y)?' hidden':'')+'><th data-x="-1" scope="row">'+(y+1)+'</th>'+rowCells+'</tr>').join('')+'</tbody>';
    g.byColumn=new Map(xs.map((x,i)=>[x,i+1]));
    g.byRow=new Map(ys.map((y,i)=>[y,grid.rows[i+1]]));
    const s=current();
    prepareRuleWindow(model,book.index,xs,ys);
    for(const [y,tr] of g.byRow){
      if(tr.hidden)continue;
      for(const [x,j] of g.byColumn){
        const td=tr.cells[j];
        const v=valueAt(x,y),st=styleAt(x,y);
        if(v!==''||st!==EMPTY_STYLE||tableAt(x,y,s)||s.rules?.length||sparkAt(x,y,s)||s.notes?.[ref(x,y)]||s.threads?.[ref(x,y)]||validationAt(x,y,s))paint(td,x,y);
        if(main)td.id='cell-'+ref(x,y);
      }
    }
    for(const rule of s.filters||(s.filter?[s.filter]:[])){
      const i=g.byColumn.get(rule.x);
      if(i)grid.rows[0].cells[i].classList.add('filtered');
    }
    for(const tr of grid.rows){
      const y=Number(tr.dataset.y),fixedY=y<g.y.fixed;
      tr.classList.toggle('pinned-row',fixedY&&y>=0);
      tr.style.height=(y===-1?g.top:g.y.size(y))+'px';
      for(const td of tr.cells){
        const x=columnIndex(td);
        const fixedX=x<g.x.fixed;
        td.classList.toggle('pinned-col',fixedX&&x>=0);
        td.style.width=(x===-1?g.left:g.x.size(x))+'px';
        if(x>=0)td.style.left='var(--x'+x+')';
        if((fixedY&&y>=0&&y===g.y.fixed-1)||(fixedX&&x>=0&&x===g.x.fixed-1))td.classList.add('edge');
      }
    }
    drawMerges(merges,g);gridTextOverflow(s,g);
    if(main)setupHeaders();
    mountOutline(g,s,grid);
    if(main){
      paintSelection();
      if(!splitState&&[bar,edit].includes(document.activeElement))showReferences(document.activeElement);
    }else for(const el of grid.querySelectorAll('button,input,select,[tabindex],a'))el.inert=true;
  }
  for(const x of xs)grid.style.setProperty('--x'+x,g.x.screen(x)+'px');
  for(const old of g.prevCols||[])if(!g.byColumn.has(old))grid.style.removeProperty('--x'+old);
  g.prevCols=xs;
  for (const [y,tr] of g.byRow) tr.style.top=g.y.screen(y)+'px';
  if(main)placeOverlays();
}
function cellBox(x,y){
  const g=gridState;
  const merge=mergeAt(x,y);
  return {offsetTop:view.scrollTop/g.scale+g.y.screen(y),offsetLeft:view.scrollLeft/g.scale+g.x.screen(x),offsetWidth:merge?g.x.start(merge[2]+1)-g.x.start(merge[0]):g.x.size(x),offsetHeight:merge?g.y.start(merge[3]+1)-g.y.start(merge[1]):g.y.size(y)};
}
function placeOverlays(){
  drawTraceArrows();
  if(!edit.hidden){
    const box=cellBox(a.x,a.y);
    edit.style.top=box.offsetTop+'px';edit.style.left=box.offsetLeft+'px';
  }
  placeCharts();
  if(pageLayerState)placePageBreaks();
}
// Keep keyboard focus on the stable grid as its visible rows are replaced.
function focusGrid(){
  const target=current()?.chartSheet&&$('chartStage')||grid;
  target.focus({preventScroll:true});
}
function paintSelection(){
  if(splitState)rememberSplitCell();
  const [l,t,r,d]=selectionLimits(),g=gridState,mask=activeAreas();
  for(const x of g.columns)grid.rows[0].cells[g.byColumn.get(x)].classList.toggle('active',mask?mask.cols.has(x):x>=l&&x<=r);
  for(const [y,tr] of g.byRow){
    const inRow=mask?mask.rows.has(y):y>=t&&y<=d;
    tr.cells[0].classList.toggle('active',inRow);
    for(const [x,j] of g.byColumn){
      const td=tr.cells[j],sel=inRow&&(mask?mask.cells.has(selectionKey(x,y)):x>=l&&x<=r);
      td.classList.toggle('sel',sel);td.classList.toggle('focus',x===a.x&&y===a.y);
      if(sel)td.setAttribute('aria-selected','true');else td.removeAttribute('aria-selected');
      td.classList.toggle('handle',!mask&&!activeBand()&&sel&&x===r&&y===d);
      td.classList.toggle('copied',clipboard?.source===current()&&(clipboard.mask?clipboard.mask.cells.has(selectionKey(x,y)):inRect(x,y,clipboard.bounds)));
    }
  }
  paintSpill();
  const active=cell(a.x,a.y),previous=grid.getAttribute('aria-activedescendant');
  if(previous&&previous!==active?.id)document.getElementById(previous)?.removeAttribute('aria-label');
  if(active?.id&&!active.hidden){
    const control=active.querySelector('input[type=checkbox]');
    const label=control?(control.checked?'checked':'unchecked'):active.textContent||'blank';
    active.setAttribute('aria-label',ref(a.x,a.y)+' '+label);
    grid.setAttribute('aria-activedescendant',active.id);
  }else grid.removeAttribute('aria-activedescendant');
}
function revealCell(x,y,center=false){
  const g=gridState;
  if(x>=cols||y>=rows||!g.x)resizeWindow();
  const nx=g.x.reveal(x,view.scrollLeft/g.scale,center), ny=g.y.reveal(y,view.scrollTop/g.scale,center);
  view.scrollLeft=Math.round(nx*g.scale);
  view.scrollTop=Math.round(ny*g.scale);
  showWindow();
}
function layout(){
  gridState.breakPlan=null;
  $('app').classList.toggle('chart-mode',!!current().chartSheet);
  preparePageBreaks();
  resizeWindow();
  showWindow(true);drawCharts();placeOverlays();
}
function growAtEdge(view=$("viewport")){
  if(splitState)readSplitScroll();
  const edgeX=view.scrollLeft+view.clientWidth>=view.scrollWidth-3;
  const edgeY=view.scrollTop+view.clientHeight>=view.scrollHeight-3;
  if((cols<maxCols&&edgeX)||(rows<maxRows&&edgeY&&!gridState.filters)){
    if(edgeX)cols=Math.min(maxCols,cols+26);
    if(edgeY&&!gridState.filters)rows=Math.min(maxRows,rows+500);
    applyGridMetrics();
  }
}
function watchViewport(){
  view.addEventListener('scroll',()=>{
    if(gridState.frame)return;
    gridState.frame=requestAnimationFrame(()=>{
      gridState.frame=0;
      growAtEdge();
      showWindow();
    });
  },{passive:true});
}

function goTo(text){
  let input=text.trim();
  const addresses=areaAddresses(input);
  if(addresses.length>1)return goToAreas(addresses);
  const [token]=structuredTokens(input);
  const source=tableByName(token?.raw===input&&!token.external?token.name:input);
  if(source){
    const area=token?tableReferenceRange(source.table,token.spec,a.y):source.table.range;
    if(!area)throw Error('Unknown table section or column.');
    input=quoteSheet(book.sheets[source.i].name)+'!'+selectionAddress(area);
  }
  const named=namedSource(input);
  let index=named.i;
  if(named.source!==input){
    const targets=nameAreas(named.source,index);
    if(targets.length>1)return goToAreas(targets.map(t=>quoteSheet(book.sheets[t.i].name)+'!'+selectionAddress(t.range)));
    input=selectionAddress(targets[0].range);index=targets[0].i;
  }
  const sep=input.lastIndexOf('!');
  if(sep>=0){
    const target=input.slice(0,sep).replace(/^'|'$/g,'').replaceAll("''","'");
    index=book.sheets.findIndex(s=>s.name.toLowerCase()===target.toLowerCase());
    if(index<0)throw Error('Unknown sheet '+target);
    input=input.slice(sep+1);
  }
  const parts=input.toUpperCase().replaceAll('$','').split(':');
  if(parts.length>2)throw Error('Use A1, a range, or a named range.');
  const [x,y]=position(parts[0]),[endX,endY]=position(parts.at(-1));
  if(Math.max(x,endX)>=maxCols||Math.max(y,endY)>=maxRows)throw Error('Address must be between A1 and XFD1048576');
  if(index!==book.index)switchTo(index);
  if(gridState.x.hidden(x)||gridState.y.hidden(y))throw Error('That cell is hidden. Clear the filter or unhide it first.');
  if(parts.length===2){
    const fullY=Math.abs(endY-y)===maxRows-1,fullX=Math.abs(endX-x)===maxCols-1;
    if(fullX&&fullY)return selectBand('both',0,0,{x,y},true);
    if(fullY)return selectBand('x',x,endX,{x,y},true);
    if(fullX)return selectBand('y',y,endY,{x,y},true);
  }
  select(x,y);
  if(parts.length===2)select(endX,endY,true,false);
}

function repaintEdits(previous){
  refreshAuditing();
  const s=current(),g=gridState,extent=usedBounds(s);
  if(s.pageBreakPreview||g.filters||model.readsFormats||activeFilters(s).length||s.tables?.length||extent.multiline.length||g.hasHeightAdjustments||extent.x>=cols||extent.y>=rows||s.rules?.length||s.sparklines?.length||s.merges?.length||s.wrap){
    layout();highlight();return;
  }
  for(const [y,tr] of g.byRow){
    for(const [x,j] of g.byColumn){
      const td=tr.cells[j],v=valueAt(x,y);
      if((previous[y]?.[x]??'')===v&&!(x===a.x&&y===a.y)&&!isStaleResult(x,y)&&!td.classList.contains('stale'))continue;
      const wasFixed=td.classList.contains('pinned-col'),wasEdge=td.classList.contains('edge');
      paint(td,x,y);
      td.classList.toggle('pinned-col',wasFixed);td.classList.toggle('edge',wasEdge);
    }
  }
  gridTextOverflow(s,g);highlight();
  if(splitState)showSplitViews(true);
  if(s.charts||s.plots?.length||s.drawings?.length||s.shapes?.length||s.controls?.length||s.slicers?.length){drawCharts();placeOverlays()}
}

