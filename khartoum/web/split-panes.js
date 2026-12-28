'use strict';
// One stable keyboard/editor surface moves between panes. The other surfaces
// share the same sparse axes, workbook, formula results and grid painter.
let splitState=null;
const dividerSize=8;
function paneLabel(name){
  return {topLeft:'Top left',topRight:'Top right',bottomLeft:'Bottom left',bottomRight:'Bottom right'}[name];
}
function rememberSplitCell(){
  const p=splitState.spec;
  p.cells[p.active]=[a.x,a.y];
}
function toggleSplit(){
  const s=current();
  if(s.chartSheet)throw Error('Choose a worksheet to split.');
  if(s.split)return removeDivider();
  const g=gridState,band=activeBand()?.axis;
  const topLeft=[firstVisibleIndex(g.x),firstVisibleIndex(g.y)];
  const vertical=band==='x'||a.x>0&&band!=='y';
  const horizontal=band==='y'||a.y>0&&band!=='x';
  const middle=!horizontal&&!vertical;
  const bottomRight=[...topLeft];
  const distance=(metric,k,n)=>{
    const center=middle||n<=topLeft[k]||metric.screen(n)>=metric.viewport;
    const px=center?Math.round(metric.viewport/2):metric.screen(n);
    bottomRight[k]=center?metric.coordinate(metric.indexAt(metric.scroll+px))??topLeft[k]:n;
    return Math.max(1,Math.round(px*splitTwips));
  };
  const x=vertical||middle?distance(g.x,0,a.x):0;
  const y=horizontal||middle?distance(g.y,1,a.y):0;
  const p={x,y,topLeft,bottomRight,cells:{}},names=paneNames(p);
  p.active=middle?'topLeft':names.at(-1);
  for(const name of names)p.cells[name]=paneOrigin(p,name);
  p.cells[p.active]=[a.x,a.y];
  change(()=>{
    delete s.freeze;delete s.freezeCols;delete s.freezeRows;
    s.split=p;
  },true);
  focusGrid();
}
function removeDivider(axis){
  const s=current(),p=s.split;
  if(!p)return;
  change(()=>{
    if(!axis||!p.x||!p.y){delete s.split;return}
    const k=axis==='x'?0:1,far=paneSides(p.active)[k];
    const copy={...p,[axis]:0,topLeft:[...p.topLeft],bottomRight:[...p.bottomRight],cells:{}};
    copy.topLeft[k]=copy.bottomRight[k]=(far?p.bottomRight:p.topLeft)[k];
    for(const name of paneNames(copy)){
      const old=far?(k?name.replace('top','bottom'):name.replace('Left','Right')):name;
      if(old===p.active)copy.active=name;
      copy.cells[name]=[...p.cells[old]];
    }
    s.split=copy;
  },true);
  revealCell(a.x,a.y);focusGrid();
}
function dividerLimits(axis){
  const frame=$('paneFrame'),vertical=axis==='x';
  const size=(vertical?frame.clientWidth:frame.clientHeight)-dividerSize;
  const min=Math.max(0,Math.min(vertical?154:87,Math.floor(size/2)));
  return [min,Math.max(min,size-min)];
}
function clampDivider(axis,n){
  const [low,high]=dividerLimits(axis);
  return Math.min(high,Math.max(low,Math.round(n)));
}
function moveDivider(axis,n){
  const p=current().split;
  const next=Math.round(clampDivider(axis,n)*splitTwips/gridState.scale);
  if(p&&next&&p[axis]!==next)change(()=>p[axis]=next,true);
}
function splitDivider(axis){
  const el=element('div','split-divider '+axis),vertical=axis==='x',edge=vertical?'left':'top';
  el.tabIndex=0;el.dataset.axis=axis;
  el.setAttribute('role','separator');
  el.setAttribute('aria-label',vertical?'Column split':'Row split');
  el.setAttribute('aria-orientation',vertical?'vertical':'horizontal');
  el.title='Drag or use arrow keys to resize · Double-click or Delete to remove';
  el.ondblclick=()=>attempt(()=>removeDivider(axis));
  el.onkeydown=e=>{
    const step=e.shiftKey?1:12;
    const delta=e.key===(vertical?'ArrowLeft':'ArrowUp')?-step:e.key===(vertical?'ArrowRight':'ArrowDown')?step:0;
    if(delta)attempt(()=>moveDivider(axis,parseFloat(el.style[edge])+delta));
    else if(e.key==='Delete'||e.key==='Backspace')attempt(()=>removeDivider(axis));
    else if(e.key==='Escape'||e.key==='Enter')focusGrid();
    else return;
    e.preventDefault();e.stopPropagation();
  };
  el.onpointerdown=e=>{
    if(e.button!==0)return;
    e.preventDefault();el.setPointerCapture(e.pointerId);
    const start=parseFloat(el.style[edge]),pointer=ev=>vertical?ev.clientX:ev.clientY,from=pointer(e);
    let pos=start;
    el.classList.add('moving');
    el.onpointermove=event=>{
      pos=clampDivider(axis,start+pointer(event)-from);
      el.style[edge]=pos+'px';
    };
    el.onpointercancel=el.onpointerup=event=>{
      el.classList.remove('moving');
      el.onpointermove=el.onpointercancel=el.onpointerup=null;
      el.style[edge]=start+'px';
      if(event.type==='pointerup'&&pos!==start)attempt(()=>moveDivider(axis,pos));
    };
  };
  return el;
}
function makeSplitPeer(name){
  const port=element('div','split-viewport'),canvas=element('div','split-canvas'),table=element('table','split-grid');
  const layer=element('div','split-charts'),breaks=element('div','split-pageBreakLayer');
  port.setAttribute('aria-hidden','true');port.tabIndex=-1;
  layer.inert=breaks.inert=true;breaks.hidden=true;
  canvas.append(table,layer,breaks);port.append(canvas);
  const peer={name,port,canvas,table,layer,breaks};
  port.addEventListener('scroll',()=>{
    if(!port.isConnected||peer.frame||port.scrollLeft===peer.left&&port.scrollTop===peer.top)return;
    peer.frame=requestAnimationFrame(()=>{
      peer.frame=0;
      if(!port.isConnected)return;
      growAtEdge(port);showWindow();
    });
  },{passive:true});
  table.onpointerdown=e=>{
    if(e.button!==0&&e.button!==2)return;
    const c=e.target.closest('td,th');
    if(!c)return;
    if(pickReference(e,c)){picking.pane=port;return}
    if(e.pointerType==='touch'){
      const tap=event=>{
        table.onpointerup=table.onpointercancel=null;
        if(event.type==='pointerup')attempt(()=>pointInSplit(event,peer,c));
      };
      table.onpointerup=table.onpointercancel=tap;return;
    }
    e.preventDefault();attempt(()=>pointInSplit(e,peer,c));
  };
  table.onpointerover=e=>{
    const c=e.target.closest(picking?.axis?'td,th':'td');
    if(picking&&c)extendPick(c);
  };
  return peer;
}
function layoutSplitFrame(s){
  const frame=$('paneFrame'),spec=s.chartSheet?null:s.split;
  if(splitState&&splitState.spec!==spec){
    for(const peer of splitState.peers)peer.port.remove();
    for(const el of Object.values(splitState.handles))el.remove();
    delete view.dataset.pane;
    for(const key of ['left','top','width','height'])view.style[key]='';
    frame.classList.remove('divided');splitState=null;
  }
  if(!spec)return;
  if(!splitState){
    const main={port:view,table:grid,g:gridState,name:spec.active},handles={};
    const peers=paneNames(spec).filter(name=>name!==spec.active).map(makeSplitPeer);
    for(const axis of ['x','y'])if(spec[axis])handles[axis]=splitDivider(axis);
    frame.classList.add('divided');
    frame.append(...peers.map(p=>p.port),...Object.values(handles));
    splitState={spec,main,peers,handles,all:[main,...peers]};
  }
  const {all,handles}=splitState;
  const scale=zoom/100;
  for(const [axis,el] of Object.entries(handles)){
    const pos=clampDivider(axis,spec[axis]*scale/splitTwips),[lo,hi]=dividerLimits(axis);
    el.style[axis==='x'?'left':'top']=pos+'px';
    el.setAttribute('aria-valuemin',lo);el.setAttribute('aria-valuemax',hi);el.setAttribute('aria-valuenow',pos);
    el.setAttribute('aria-valuetext',pos+' pixels');
  }
  const width=frame.clientWidth,height=frame.clientHeight;
  const x=handles.x?parseFloat(handles.x.style.left):width,y=handles.y?parseFloat(handles.y.style.top):height;
  for(const {port,name} of all){
    const [right,bottom]=paneSides(name);
    const left=right?x+dividerSize:0,top=bottom?y+dividerSize:0;
    port.dataset.pane=name;
    Object.assign(port.style,{left:left+'px',top:top+'px',width:(right?width-left:x)+'px',height:(bottom?height-top:y)+'px'});
  }
  return width;
}

// Use one logical offset per side. A pair of views with the same side also
// has the same viewport size and native scrollbar scale. Read both changed
// axes before writing any scroll positions, including simultaneous gestures.
function readSplitScroll(){
  const {all,offsets}=splitState;
  for(const node of all){
    const {port,g,name}=node,[right,bottom]=paneSides(name);
    if(port.scrollLeft!==node.left)offsets[+right][0]=port.scrollLeft*g.x.ratio/g.scale;
    if(port.scrollTop!==node.top)offsets[+bottom][1]=port.scrollTop*g.y.ratio/g.scale;
  }
}
function applySplitScroll(){
  const {all,offsets}=splitState;
  for(const node of all){
    const {port,g,name}=node,[right,bottom]=paneSides(name);
    const x=Math.round(offsets[+right][0]*g.scale/g.x.ratio),y=Math.round(offsets[+bottom][1]*g.scale/g.y.ratio);
    if(x!==port.scrollLeft)port.scrollLeft=x;
    if(y!==port.scrollTop)port.scrollTop=y;
    node.left=port.scrollLeft;node.top=port.scrollTop;
  }
}
function measureSplitViews(){
  const base=gridState,{scale,top,left,outline}=base,{spec,peers}=splitState;
  for(const peer of peers){
    const {port,canvas,table}=peer;
    const w=Math.max(1,Math.floor(port.clientWidth/scale)),h=Math.max(1,Math.floor(port.clientHeight/scale));
    const x=Object.create(base.x),y=Object.create(base.y);
    x.setViewport(w,14000000/scale);y.setViewport(h,14000000/scale);
    peer.g={w,h,scale,top,left,outline,x,y,filters:base.filters,signature:'',byColumn:new Map(),byRow:new Map()};
    canvas.style.cssText=$('canvas').style.cssText;
    canvas.style.width=x.physical+'px';canvas.style.height=y.physical+'px';
    table.style.cssText='width:'+w+'px;height:'+h+'px';
    table.classList.toggle('plain',!!current().hideGrid);
    peer.breaks.hidden=!pageLayerState;
  }
  splitState.offsets??=[spec.topLeft,spec.bottomRight].map(([x,y])=>[
    Math.max(0,base.x.start(x)-left),Math.max(0,base.y.start(y)-top)
  ]);
  applySplitScroll();
}
function showSplitViews(force){
  readSplitScroll();applySplitScroll();
  const {spec,all,main}=splitState;
  for(const node of all){
    const {name,port,table,g}=node;
    const signature=port.scrollLeft+' '+port.scrollTop;
    if(node!==main&&!force&&g.signature&&node.last===signature)continue;
    node.last=signature;
    renderGridWindow(g,table,port,force);
    if(node!==main){
      placeCharts(g,port,node.layer);
      if(pageLayerState)placePageBreaks(g,port,node.breaks);
    }
    const [right,bottom]=paneSides(name);
    const origin=axis=>axis.coordinate(axis.indexAt(axis.scroll+axis.leading+Math.min(axis.normal/2,axis.ratio/g.scale/2)))??0;
    (right?spec.bottomRight:spec.topLeft)[0]=origin(g.x);
    (bottom?spec.bottomRight:spec.topLeft)[1]=origin(g.y);
  }
  if([bar,edit].includes(document.activeElement))showReferences(document.activeElement);
  if(!spec.x)spec.bottomRight[0]=spec.topLeft[0];
  if(!spec.y)spec.bottomRight[1]=spec.topLeft[1];
}
function mirrorSplitObjects(charts){
  // Mirror the rendered artwork, keeping form controls and SVG ids local.
  for(const {name,layer,g,port} of splitState.peers){
    const copy=charts.cloneNode(true);
    const ids=new Map();
    for(const el of copy.querySelectorAll('[id]')){
      const id='pane-'+name+'-'+el.id;
      ids.set(el.id,id);el.id=id;
    }
    for(const el of copy.querySelectorAll('[name]'))el.removeAttribute('name');
    for(const el of copy.querySelectorAll('.cell-under'))el.classList.remove('cell-under');
    if(ids.size)for(const el of copy.querySelectorAll('*'))for(const attr of el.attributes){
      const v=attr.value.replace(/url\(#([^)]+)\)/g,(all,id)=>ids.has(id)?'url(#'+ids.get(id)+')':all);
      if(v!==attr.value)attr.value=v;
    }
    layer.replaceChildren(...copy.childNodes);
    placeCharts(g,port,layer);
  }
}
function pointInSplit(e,peer,c){
  const x=columnIndex(c),y=rowIndex(c);
  if(dirty||!edit.hidden||formulaHome)commit();
  if(!peer.port.isConnected)return;
  activateSplit(peer,false);
  const tr=y<0?grid.rows[0]:gridState.byRow.get(y);
  const td=tr?.cells[x<0?0:gridState.byColumn.get(x)];
  if(!td)return;
  if(e.button===2){if(x>=0&&y>=0)select(x,y,false,false);return}
  beginSelection(e,td);
}
function activateSplit(peer,keyboard=true){
  const {main,spec}=splitState,old=spec.active,name=peer.name;
  const [x,y]=spec.cells[name];
  readSplitScroll();rememberSplitCell();
  peer.name=old;main.name=spec.active=name;
  applyGridMetrics();showWindow(true);drawCharts();placeOverlays();
  if(keyboard){
    const shown=(axis,id)=>!axis.hidden(id)&&axis.screen(id)+axis.size(id)>axis.leading&&axis.screen(id)<axis.viewport;
    if(shown(gridState.x,x)&&shown(gridState.y,y))select(x,y,false,false);
    else select(...paneOrigin(spec,name),false,false);
  }
  focusGrid();
}
function splitFocusStops(){
  if(!splitState)return [grid];
  const {all,spec}=splitState;
  return paneNames(spec).map(name=>all.find(node=>node.name===name).table);
}
