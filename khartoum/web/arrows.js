"use strict";
// The table is virtualized. Position arrows from the same axis metrics as
// the cells so zoom, frozen panes, filtered rows and large jumps all track.
function drawTraceArrows(){
  if(!tracer?.edges)return;
  const g=gridState,i=book.index,ns='http://www.w3.org/2000/svg';
  let svg=$('trace-arrows');
  if(!svg){
    svg=document.createElementNS(ns,'svg');
    svg.id='trace-arrows';svg.setAttribute('aria-hidden','true');$('canvas').append(svg);
  }
  svg.replaceChildren();
  svg.setAttribute('width',g.w-g.left);svg.setAttribute('height',g.h-g.top);
  svg.setAttribute('viewBox',[g.left,g.top,g.w-g.left,g.h-g.top].join(' '));
  svg.style.left=view.scrollLeft/g.scale+g.left+'px';svg.style.top=view.scrollTop/g.scale+g.top+'px';
  function draw(tag,attrs,parent=svg){
    const node=document.createElementNS(ns,tag);
    for(const [key,value] of Object.entries(attrs))node.setAttribute(key,value);
    parent.append(node);
    return node;
  }
  function span(axis,start,end){
    const frozen=start<axis.fixed;
    const pos=axis.screen(start),last=axis.screen(end)+axis.size(end);
    const low=frozen?axis.heading:axis.leading,high=axis.viewport;
    const left=Math.max(low,pos),right=Math.min(last,high);
    const size=Math.max(0,right-left);
    return {left,size,limit:left>high?high-6:low+6};
  }
  function anchor(first,last){
    const start=auditPoint(first),end=auditPoint(last);
    if(start.i!==i)return null;
    const col=span(g.x,start.x,end.x),row=span(g.y,start.y,end.y);
    const shown=col.size>0&&row.size>0;
    return {col,row,shown,x:col.size?col.left+Math.min(30,col.size*.34):col.limit,
      y:row.size?row.left+Math.min(row.size*.73,25):row.limit};
  }
  function anotherTab(point,other,left){
    const x=point.x+(left?-1:1)*Math.min(48,Math.max(20,point.col.size*.4));
    const cx=Math.min(g.w-14,Math.max(g.left+14,x));
    const cy=point.y>g.top+34?point.y-24:point.y+24;
    return {x:cx,y:cy,shown:true,other};
  }
  const areas=new Set(),remote=new Set(),arrows=new Set();
  let drawn=0;
  for(const edge of tracer.edges){
    if(drawn>=180)break;
    const {first,last,owner,bad}=edge;
    let from=anchor(first,last),to=anchor(owner,owner);
    if(!from?.shown&&!to?.shown)continue;
    if(!from)from=anotherTab(to,first,true);
    if(!to)to=anotherTab(from,owner,false);
    const color=bad?'var(--danger)':'var(--link)';
    if(first!==last&&from.col&&from.shown&&!areas.has(first+':'+last)){
      areas.add(first+':'+last);
      draw('rect',{x:from.col.left+1.5,y:from.row.left+1.5,width:Math.max(0,from.col.size-3),height:Math.max(0,from.row.size-3),
        stroke:color,'stroke-width':1.6,'fill-opacity':.06,fill:color,rx:2,class:'trace-range'});
    }
    const key=[from.x,from.y,to.x,to.y].join('/');
    if(arrows.has(key))continue;
    arrows.add(key);
    const dx=to.x-from.x,dy=to.y-from.y,len=Math.hypot(dx,dy);
    const external=from.other!=null||to.other!=null;
    if(len<1){
      if(owner===first)draw('circle',{cx:to.x,cy:to.y-5,r:8,stroke:color,'stroke-width':2,fill:'none'});
      continue;
    }
    const ux=dx/len,uy=dy/len;
    const tail=from.other!=null?8:3,tip=to.other!=null?9:3;
    const x=to.x-tip*ux,y=to.y-tip*uy,size=Math.min(9,len*.3);
    const line=draw('line',{x1:from.x+ux*tail,y1:from.y+uy*tail,x2:x-ux*size*.6,y2:y-uy*size*.6,
      stroke:color,'stroke-width':2,'stroke-linecap':'round',class:'trace-line'});
    if(external||!from.shown||!to.shown)line.setAttribute('stroke-dasharray','4 5');
    draw('path',{d:'M'+x+','+y+'l'+(-ux-uy*.48)*size+','+(-uy+ux*.48)*size+'l'+uy*size*.96+','+(-ux)*size*.96+'Z',fill:color});
    if(from.shown&&from.other==null)draw('circle',{cx:from.x,cy:from.y,r:3.3,fill:color});
    const point=from.other!=null?from:to;
    if(external&&!remote.has(point.x+'/'+point.y)){
      remote.add(point.x+'/'+point.y);
      const box=draw('g',{transform:'translate('+point.x+','+point.y+')',class:'trace-other-sheet'});
      draw('rect',{x:-9,y:-7,width:18,height:14,rx:2,fill:'var(--surface)',stroke:color,'stroke-width':1.6},box);
      draw('path',{d:'M-8 -2H8M-3 -2V7M-8 2H8',stroke:color,fill:'none'},box);
    }
    drawn++;
  }
}
