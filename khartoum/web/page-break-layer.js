'use strict';
// Reuse the complete PDF plan once per layout, then project only its visible
// page rectangles while scrolling. Repeated titles don't move the break.
let pageLayerState=null,breakDrag=null;
function breakGeometry(plan,s){
  const areas=new Map(),pages=[],lines=[];
  const first=slice=>slice.ids[slice.repeated];
  for(const [i,leaf] of plan.pages.entries()){
    if(!leaf.x)continue;
    const key=leaf.areaIndex;
    if(!areas.has(key))areas.set(key,{area:leaf.area,pages:[],leaf,areaIndex:key});
    const page={i,range:[first(leaf.x),first(leaf.y),leaf.x.ids.at(-1),leaf.y.ids.at(-1)]};
    areas.get(key).pages.push(page);pages.push(page);
  }
  for(const {area,pages,leaf,areaIndex} of areas.values()){
    for(const [k,axis] of ['x','y'].entries()){
      const parts=Array.from(new Set(pages.map(p=>p.range[k]))).sort((a,b)=>a-b);
      const start=area[k],end=area[k+2]+1,base={axis,area,leaf,areaIndex};
      lines.push({...base,id:start,edge:'start'},{...base,id:end,edge:'end'});
      const breaks=plan.pref.fit==='page'||axis==='x'&&plan.pref.fit!=='actual'?[]:s.page?.[breakKey(axis)]||[];
      for(let j=1;j<parts.length;j++){
        const n=parts[j],ids=leaf.axes[axis].ids;
        const last=ids[lowerBound(ids,n)-1];
        const manual=breaks.find(v=>v>last&&v<=n);
        lines.push({...base,id:manual??n,first:parts[j-1],manual:manual!=null});
      }
    }
  }
  return {areas:[...areas.values()],pages,lines};
}
function selectPrintPage(i){
  const state=pageLayerState,leaf=state?.plan?.pages[i];
  if(!leaf)return;
  if(!leaf.x){printDialog(i);return}
  const x=leaf.x.ids[leaf.x.repeated],y=leaf.y.ids[leaf.y.repeated];
  select(x,y);
  const scroll=(axis,n)=>Math.max(0,(axis.start(n)-axis.leading-8)*gridState.scale/axis.ratio);
  view.scrollTo(scroll(gridState.x,x),scroll(gridState.y,y));
  showWindow();focusGrid();
}
function updateBreakPage(){
  const state=pageLayerState;
  if(!state?.picker)return;
  const page=state.pages.find(p=>inRect(a.x,a.y,p.range));
  if(page)state.picker.value=String(page.i);
}
function preparePageBreaks(){
  const s=current(),enabled=!!s.pageBreakPreview&&!s.chartSheet;
  const layer=$('pageBreakLayer'),tools=$('breakTools'),mode=$('pageMode');
  mode.setAttribute('aria-pressed',String(enabled));
  mode.hidden=!!s.chartSheet;
  if(!enabled&&!pageLayerState)return;
  if(breakDrag)finishBreakDrag(null,true);
  pageLayerState=null;layer.replaceChildren();tools.replaceChildren();
  layer.hidden=tools.hidden=!enabled;
  if(!enabled)return;
  const state=pageLayerState={sheet:s};
  const status=element('span','break-info');status.setAttribute('role','status');
  try{
    const plan=printPlan('sheet',printPreferences(s));state.plan=plan;
    Object.assign(state,breakGeometry(plan,s));
    const pages=plan.pages,n=pages.length;
    const picker=selectInput('Go to printed page',pages.map((p,i)=>[i,'Page '+(i+1)+' of '+n+(!p.x?' · Charts':'')]));
    picker.onchange=()=>attempt(()=>selectPrintPage(+picker.value));
    state.picker=picker;tools.append(picker);updateBreakPage();
    const pct=Math.round((pages[0]?.scale||1)*100);
    status.textContent=plan.pref.paper+' · '+(plan.pref.fit==='actual'?pct+'% print scale':plan.pref.fit==='width'?'Fit columns':'Fit sheet');
    status.title=n+(n===1?' printed page':' printed pages')+' · '+plan.pref.orientation;
  }catch(e){
    status.textContent=e.message;status.title=e.message;
    status.classList.add('break-error');status.setAttribute('role','alert');
  }
  const hint=element('span','break-hint','Drag to adjust');
  const key=element('span','break-legend');
  key.append(element('span','break-auto','Automatic'),element('span','break-manual','Manual'));
  tools.append(status,element('span','rule'),action('Breaks',breakActions,'break-menu','Rows3'),
    action('Print area',printAreaActions,'break-area','SquareDashed'),action('Page setup',()=>pageDialog(),'break-setup','Settings2'),
    action('Print / PDF',()=>printDialog(+state.picker?.value||0),'break-print','Printer'),flexSpace(),key,hint,
    action('Normal view',()=>{toggleBreakPreview()},'break-normal','Grid2X2'));
}
function breakPixel(axis,index,clip=true){
  if(index<=axis.fixed)return axis.start(index);
  const pos=axis.screen(index);
  return clip?Math.max(axis.leading,pos):pos;
}
function placePageBreaks(g=gridState,view=$('viewport'),layer=$('pageBreakLayer')){
  const state=pageLayerState;
  if(!state?.plan)return;
  const width=g.w-g.left,height=g.h-g.top;
  if(width<1||height<1)return;
  const signature=[view.scrollLeft,view.scrollTop,width,height,g.x.ratio,g.y.ratio].join(':');
  if(g.breakPlan===state&&signature===g.breakSignature)return;
  g.breakPlan=state;g.breakSignature=signature;
  Object.assign(layer.style,{width:width+'px',height:height+'px',
    left:view.scrollLeft/g.scale+g.left+'px',top:view.scrollTop/g.scale+g.top+'px'});
  layer.style.setProperty('--handle',Math.max(8,10/g.scale)+'px');
  const bounds=([l,t,r,d])=>[
    Math.max(0,breakPixel(g.x,l)-g.left),Math.max(0,breakPixel(g.y,t)-g.top),
    Math.min(width,breakPixel(g.x,r+1)-g.left),Math.min(height,breakPixel(g.y,d+1)-g.top)
  ];
  const visible=([l,t,r,d])=>r>l&&d>t;
  const fragment=document.createDocumentFragment(),ns='http://www.w3.org/2000/svg';
  const svg=(parent,tag,attrs)=>{
    const node=document.createElementNS(ns,tag);
    for(const [key,val] of Object.entries(attrs))node.setAttribute(key,val);
    parent.append(node);return node;
  };
  const shade=svg(fragment,'svg',{width,height,'aria-hidden':true,class:'break-shade'});
  const maskId=layer.id?'print-mask':'print-'+view.dataset.pane;
  const mask=svg(shade,'mask',{id:maskId,maskUnits:'userSpaceOnUse',x:0,y:0,width,height});
  svg(mask,'rect',{width,height,fill:'white'});
  for(const area of state.areas){
    const box=bounds(area.area);if(!visible(box))continue;
    const [l,t,r,d]=box;
    svg(mask,'rect',{x:l,y:t,width:r-l,height:d-t,fill:'black'});
  }
  svg(shade,'rect',{width,height,mask:'url(#'+maskId+')',fill:'currentColor'});
  for(const page of state.pages){
    const box=bounds(page.range);if(!visible(box))continue;
    const [l,t,r,d]=box,w=r-l,h=d-t;
    if(w*g.scale<54||h*g.scale<28)continue;
    const text=element('div','break-page','Page '+(page.i+1));
    text.setAttribute('aria-hidden','true');
    Object.assign(text.style,{left:l+'px',top:t+'px',width:w+'px',height:h+'px',
      fontSize:Math.min(78/g.scale,w/5,h*.35)+'px'});
    fragment.append(text);
  }
  for(const line of state.lines){
    const {axis,id,edge,manual}=line,h=axis==='x',gauge=g[axis];
    const pos=breakPixel(gauge,id,false),at=pos-gauge.heading;
    if((id>gauge.fixed&&pos<gauge.leading)||at<0||at>(h?width:height))continue;
    const [l,t,r,d]=bounds(line.area),start=h?t:l,size=h?d-t:r-l;
    if(size<=0)continue;
    const kind=edge?'outer':manual?'manual':'automatic';
    const label=(edge?'Resize print area '+(edge==='start'?'from ':'through '):'Move '+kind+' page break before ')+breakLabel(axis,id-(edge==='end'?1:0));
    const el=button(label,null,()=>editBreakLine(line));
    el.onclick=e=>{if(!e.detail)attempt(()=>editBreakLine(line))};
    el.className='break-line break-'+axis+' '+kind;
    el.dataset.axis=axis;el.dataset.index=id;el.dataset.area=line.areaIndex;
    if(edge)el.dataset.edge=edge;
    el.style[h?'left':'top']=at+'px';el.style[h?'top':'left']=start+'px';
    el.style[h?'height':'width']=size+'px';
    el.onpointerdown=e=>beginBreakDrag(e,line);
    el.onkeydown=e=>{
      let n=id;
      if(e.key===(h?'ArrowRight':'ArrowDown'))n++;
      else if(e.key===(h?'ArrowLeft':'ArrowUp'))n--;
      else if(e.key==='Delete'&&manual)n=0;
      else return;
      e.stopPropagation();e.preventDefault();attempt(()=>moveBreakLine(line,n));
    };
    fragment.append(el);
  }
  layer.replaceChildren(fragment);
  if(breakDrag)layer.append(breakDrag.ghost);
}

function beginBreakDrag(e,line){
  if(e.button!==0||breakDrag||!e.isPrimary)return;
  e.preventDefault();e.stopPropagation();
  const layer=$('pageBreakLayer'),ghost=element('div','break-ghost '+line.axis);
  ghost.hidden=true;ghost.append(element('span'));
  layer.append(ghost);layer.setPointerCapture(e.pointerId);
  breakDrag={line,ghost,id:e.pointerId,start:e,frame:0,n:line.id};
  layer.onpointermove=event=>{
    const drag=breakDrag;
    if(!drag||event.pointerId!==drag.id)return;
    drag.point=event;
    if(!drag.frame)drag.frame=requestAnimationFrame(previewBreakDrag);
  };
  layer.onpointerup=event=>finishBreakDrag(event);
  layer.onpointercancel=layer.onlostpointercapture=event=>finishBreakDrag(event,true);
  window.addEventListener('keydown',cancelBreakDrag,true);
}
function cancelBreakDrag(e){
  if(e.key!=='Escape')return;
  e.preventDefault();e.stopPropagation();finishBreakDrag(null,true);
}
function previewBreakDrag(scroll=true){
  const drag=breakDrag;if(!drag||!drag.point)return;
  drag.frame=0;
  const layer=$('pageBreakLayer'),g=gridState,h=drag.line.axis==='x',axis=h?g.x:g.y;
  const key=h?'clientX':'clientY',pos=drag.point[key];
  if(drag.ghost.hidden&&Math.abs(pos-drag.start[key])<3)return;
  const box=view.getBoundingClientRect(),from=h?box.left:box.top;
  const space=(h?view.clientWidth:view.clientHeight),px=pos-from;
  const step=px<axis.leading*g.scale-4?-1:px>space-16?1:0;
  if(scroll===true&&step){
    const old=h?view.scrollLeft:view.scrollTop;
    if(h)view.scrollLeft+=24*step;else view.scrollTop+=20*step;
    if(old!==(h?view.scrollLeft:view.scrollTop)){growAtEdge();showWindow();drag.frame=requestAnimationFrame(previewBreakDrag)}
  }
  const raw=px/g.scale;
  const logical=raw+(raw>=axis.leading?axis.scroll:0);
  const index=axis.indexAt(Math.max(axis.heading,logical));
  const cut=logical>=(axis.edge(index)+axis.edge(index+1))/2?index+1:index;
  const n=Math.max(0,Math.min(axis.count,axis.coordinate(cut)??axis.count));
  drag.n=n;
  const offset=breakPixel(axis,n)-axis.heading;
  const {ghost,line}=drag,other=h?drag.point.clientY-box.top:drag.point.clientX-box.left;
  const cross=(h?g.h-g.top:g.w-g.left),anchor=other/g.scale-(h?g.top:g.left);
  ghost.hidden=false;ghost.style[h?'left':'top']=offset+'px';
  const tip=ghost.firstChild;
  tip.style[h?'top':'left']=Math.max(0,Math.min(cross-(h?46:185)/g.scale,anchor+12/g.scale))+'px';
  const remove=line.manual&&(n<=line.area[h?0:1]||n>line.area[h?2:3]);
  tip.textContent=remove?'Remove break':(line.edge?(line.edge==='start'?'Start at ':'End at '):'Before ')+breakLabel(line.axis,Math.max(0,n-(line.edge==='end'?1:0)));
  tip.style.fontSize=12/g.scale+'px';
  tip.classList.toggle('reverse',px>space-(h?190:60));
}
function finishBreakDrag(e,cancel=false){
  const drag=breakDrag;
  if(!drag||e&&drag.id!==e.pointerId)return;
  const layer=$('pageBreakLayer');
  window.removeEventListener('keydown',cancelBreakDrag,true);
  if(drag.frame)cancelAnimationFrame(drag.frame);
  if(!cancel&&e){drag.point=e;previewBreakDrag(false)}
  breakDrag=null;
  layer.onpointermove=layer.onpointerup=layer.onpointercancel=layer.onlostpointercapture=null;
  if(layer.hasPointerCapture(drag.id))layer.releasePointerCapture(drag.id);
  drag.ghost.remove();
  if(cancel)return;
  attempt(()=>drag.ghost.hidden?editBreakLine(drag.line):moveBreakLine(drag.line,drag.n));
}
