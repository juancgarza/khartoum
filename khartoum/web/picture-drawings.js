"use strict";
function validatePictureDrawing(p,keys){
  if(!p||!validDrawingIdentity(p)||p.hyperlink&&!validDrawingLink(p.hyperlink)||!(keys?keys.has(p.key):assetByKey(p.key))||typeof p.alt!=='string'||p.alt.length>32767||
     ![p.x,p.y,p.dx,p.dy,p.width,p.height].every(Number.isInteger)||p.x<0||p.x>=maxCols||p.y<0||p.y>=maxRows||
     p.width<1||p.height<1||p.width>16384||p.height>16384||Math.abs(p.dx)>32768||Math.abs(p.dy)>32768||
     p.angle!=null&&(!Number.isFinite(p.angle)||Math.abs(p.angle)>360))
    throw Error('Use a valid picture anchor and whole dimensions from 1 to 16,384 pixels.');
}
function pictureExtent(s,p){
  function last(i,sizes,base,length,limit){
    while(i<limit-1&&(length-=sizes?.[i]||base)>0)i++;
    return i;
  }
  return [last(p.x,s.widths,126,p.width+p.dx,maxCols),last(p.y,s.heights,27,p.height+p.dy,maxRows)];
}
function drawingImage(p){
  const img=element('img');
  img.alt=p.alt;img.draggable=false;
  img.src=pictureURL(assetByKey(p.key));
  if(p.angle||p.flipX||p.flipY)
    img.style.transform='rotate('+(p.angle||0)+'deg) scale('+(p.flipX?-1:1)+','+(p.flipY?-1:1)+')';
  return img;
}
function focusPicture(index){
  const pic=current().drawings?.[index];
  if(!pic)return;
  revealCell(pic.x,pic.y);
  focusDrawingElement($('charts').querySelector('[data-drawing="'+index+'"]'));
}
function movePicture(index,patch){
  const next={...current().drawings[index],...patch};
  validatePictureDrawing(next);
  change(()=>current().drawings[index]=next,true);
  focusPicture(index);
}
function removePicture(index){change(()=>current().drawings.splice(index,1),true)}
function placePicture(el,p,g,always=false){
  el.hidden=!p||!always&&(g.x.hidden(p.x)||g.y.hidden(p.y));
  if(el.hidden)return;
  const left=g.x.screen(p.x)+p.dx,top=g.y.screen(p.y)+p.dy;
  const edgeX=p.x<g.x.fixed?g.left:g.x.leading,edgeY=p.y<g.y.fixed?g.top:g.y.leading;
  Object.assign(el.style,{left:left+'px',top:top+'px',width:p.width+'px',height:p.height+'px',
    clipPath:left<edgeX||top<edgeY?'inset('+Math.max(0,edgeY-top)+'px 0 0 '+Math.max(0,edgeX-left)+'px)':''});
}
function pictureDrag(e,el,index,control=false){
  if(e.button!==0||e.target.closest('button'))return;
  e.preventDefault();e.stopPropagation();
  const field=typeof control==='string'?control:null;
  const p=current()[field||(control?'slicers':'drawings')][index],g=gridState,id=e.pointerId;
  const resize=e.target.closest('.chart-resize'),left=el.offsetLeft,top=el.offsetTop;
  const point=(axis,n)=>{
    const v=Math.max(axis.heading,n+(n>=axis.leading?axis.scroll:0));
    const i=axis.coordinate(Math.min(axis.items-1,axis.indexAt(v)));
    return [i,Math.round(v-axis.start(i))];
  };
  let patch;
  el.focus({preventScroll:true});el.setPointerCapture(id);
  el.onpointermove=ev=>{
    const dx=Math.round((ev.clientX-e.clientX)/g.scale),dy=Math.round((ev.clientY-e.clientY)/g.scale);
    if(!patch&&Math.abs(dx)+Math.abs(dy)<3)return;
    if(resize&&field){
      const clamp=v=>Math.max(8,Math.min(16384,v));
      patch={width:clamp(p.width+dx),height:clamp(p.height+dy)};
    }else if(resize&&control){
      patch={width:Math.min(4096,Math.max(148,p.width+dx)),height:Math.min(4096,Math.max(110,p.height+dy))};
    }else if(resize){
      const clamp=v=>Math.min(16384,Math.max(1,Math.round(v)));
      const scale=Math.min(16384/Math.max(p.width,p.height),Math.max(.001,1+(Math.abs(dx)>Math.abs(dy)?dx/p.width:dy/p.height)));
      patch=ev.shiftKey!==!!p.lock?{width:clamp(p.width*scale),height:clamp(p.height*scale)}:
        {width:clamp(p.width+dx),height:clamp(p.height+dy)};
    }else{
      const [x,ox]=point(g.x,left+dx),[y,oy]=point(g.y,top+dy);
      patch={x,y,dx:ox,dy:oy};
    }
    placePicture(el,{...p,...patch},g,control);
  };
  el.onpointerup=el.onpointercancel=ev=>{
    el.onpointermove=el.onpointerup=el.onpointercancel=null;
    el.releasePointerCapture(id);
    if(ev.type==='pointerup'&&patch)attempt(()=>field?moveObject(field,index,patch):control?moveSlicer(index,patch):movePicture(index,patch));
    else placePicture(el,p,g,control);
  };
}
function renderPicture(p,index){
  const el=element('div','picture-frame'),menu=element('div','chart-actions'),resize=element('div','chart-resize');
  el.dataset.drawing=index;el.tabIndex=0;el.role='group';el.setAttribute('aria-label',(p.objectName||'Picture')+' · '+p.alt);
  resize.title='Resize picture';
  menu.append(button('Edit picture','SquarePen',()=>picturePanel(index)),button('Remove picture','Trash2',()=>removePicture(index)));
  el.append(drawingImage(p),menu,resize);
  bindDrawingLink(el,p,menu);
  el.onpointerdown=e=>pictureDrag(e,el,index);
  el.ondblclick=e=>{if(!e.target.closest('button'))picturePanel(index)};
  el.onkeydown=e=>{
    if(e.target!==el||e.ctrlKey||e.metaKey)return;
    const step={ArrowLeft:[-1,0],ArrowRight:[1,0],ArrowDown:[0,1],ArrowUp:[0,-1]}[e.key];
    if(!step&&!['Enter','Delete','Backspace','Escape'].includes(e.key))return;
    e.preventDefault();e.stopPropagation();
    if(step)movePicture(index,{x:Math.max(0,Math.min(maxCols-1,p.x+step[0])),y:Math.max(0,Math.min(maxRows-1,p.y+step[1]))});
    else if(e.key==='Enter')picturePanel(index);
    else if(e.key==='Escape')focusGrid();
    else removePicture(index);
  };
  return el;
}
