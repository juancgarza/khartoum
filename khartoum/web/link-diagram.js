'use strict';
// The whole relationship list remains available beside the diagram.
// Limit drawing density independently of the graph's analysis and export.
function relationshipDiagram(layout,links,selectLink,focusOn){
  const {nodes,focus}=layout;
  const chosen=new Set(focus==null?[]:[focus]),maxCards=16;
  for(const edge of links){
    if(chosen.size+Number(!chosen.has(edge.from))+Number(!chosen.has(edge.to))>maxCards)continue;
    chosen.add(edge.from);chosen.add(edge.to);
    if(chosen.size===maxCards)break;
  }
  if(focus==null)for(const node of nodes){
    if(chosen.size===maxCards)break;
    chosen.add(node.id);
  }
  const cards=[...chosen].map(id=>nodes[id]).sort((a,b)=>a.rank-b.rank||a.group-b.group||a.id-b.id);
  const ranks=new Map();
  for(const n of cards){
    if(!ranks.has(n.rank))ranks.set(n.rank,[]);
    ranks.get(n.rank).push(n);
  }
  const shown=[];
  for(const e of links){
    if(chosen.has(e.from)&&chosen.has(e.to))shown.push(e);
    if(shown.length===36)break;
  }
  const frame=element('div','wl-frame'),board=element('div','wl-board');
  frame.setAttribute('role','group');frame.setAttribute('aria-label','Formula relationship diagram');
  const svg=document.createElementNS('http://www.w3.org/2000/svg','svg');
  svg.setAttribute('aria-hidden','true');
  board.append(svg);frame.append(board);
  const compact=matchMedia('(max-width:670px)').matches;
  const width=compact?113:168,height=compact?53:66,dx=compact?158:262,dy=compact?69:97;
  const pad=compact?10:62;
  const positions=new Map(),buttons=new Map(),lines=new Map();
  let w,h;
  if(ranks.size===1&&cards.length>1&&shown.length){
    // A mutually linked group has no first sheet. Ring placement keeps
    // both directions visible without designating a false starting point.
    const cx=compact?Math.max(79,cards.length*19):Math.max(185,cards.length*36);
    const cy=cards.length===2?0:compact?Math.max(67,cards.length*17):Math.max(93,cards.length*17);
    w=2*cx+width+(compact?20:100);h=2*cy+height+(compact?24:80);
    cards.forEach(({id},j)=>{
      const angle=2*Math.PI*j/cards.length+Math.PI;
      positions.set(id,{x:w/2+cx*Math.cos(angle),y:h/2+cy*Math.sin(angle)});
    });
  }else{
    const columns=ranks.size===1&&cards.length>1?[]:[...ranks.values()];
    if(!columns.length)for(let i=0;i<cards.length;i+=4)columns.push(cards.slice(i,i+4));
    w=(columns.length-1)*dx+width+pad*2;h=(Math.max(...columns.map(c=>c.length))-1)*dy+height+(compact?22:58);
    columns.forEach((col,i)=>col.forEach(({id},j)=>positions.set(id,{
      x:pad+width/2+i*dx,y:h/2+(j-(col.length-1)/2)*dy
    })));
  }
  board.style.width=w+'px';board.style.height=h+'px';
  svg.setAttribute('viewBox','0 0 '+w+' '+h);
  const pairs=new Set(shown.map(e=>e.key));
  function shape(parent,tag){
    const node=document.createElementNS(svg.namespaceURI,tag);parent.append(node);return node;
  }
  function outward(p,t,gap){
    const x=t.x-p.x,y=t.y-p.y;
    const factor=1/Math.max(Math.abs(x)/(width/2+gap),Math.abs(y)/(height/2+gap),.0001);
    return {x:p.x+x*factor,y:p.y+y*factor};
  }
  const xy=p=>p.x+' '+p.y;
  function route(edge){
    const {from,to,key}=edge,A=positions.get(from),B=positions.get(to),line=lines.get(key);
    const dx=B.x-A.x,dy=B.y-A.y,len=Math.hypot(dx,dy);
    line.row.style.visibility=len<12?'hidden':'';
    if(len<12)return;
    const paired=pairs.has(to*nodes.length+from),shift=paired?Math.min(56,len/6):0;
    let m={x:(A.x+B.x)/2-dy/len*shift,y:(A.y+B.y)/2+dx/len*shift};
    // A long edge passes over the intermediate column. Two sheets in
    // one column use an outer lane instead of crossing a third card.
    if(ranks.size>1&&Math.abs(dx)>width*2)m={x:m.x,y:Math.max(-24,Math.min(A.y,B.y)-height-55)};
    else if(ranks.size>1&&Math.abs(dx)<width&&Math.abs(dy)>height*2)m={x:Math.min(w+35,Math.max(-35,m.x+(dy<0?1:-1)*(width+25))),y:m.y};
    const start=outward(A,m,1),end=outward(B,m,5);
    const tip=Math.atan2(end.y-m.y,end.x-m.x)*180/Math.PI;
    const path='M'+xy(start)+' Q'+xy(m)+' '+xy(end);
    line.path.setAttribute('d',path);line.hit.setAttribute('d',path);
    line.arrow.setAttribute('transform','translate('+xy(end)+') rotate('+tip+')');
  }
  for(const e of shown){
    const row=shape(svg,'g'),title=shape(row,'title');
    title.textContent=nodes[e.from].name+' → '+nodes[e.to].name+' · '+auditNumber(e.formulas)+' formulas';
    const hit=shape(row,'path'),path=shape(row,'path'),arrow=shape(row,'path');
    hit.setAttribute('class','wl-hit');path.setAttribute('class','wl-stroke');
    arrow.setAttribute('class','wl-tip');arrow.setAttribute('d','M0 0L-10 4.8L-8 0L-10 -4.8Z');
    row.onclick=()=>selectLink(e,true);
    lines.set(e.key,{row,path,hit,arrow});route(e);
  }
  function place(btn,pos){
    btn.style.left=Math.round(pos.x-width/2)+'px';
    btn.style.top=Math.round(pos.y-height/2)+'px';
  }
  for(const node of cards){
    const {id,name,inputs,outputs}=node,pos=positions.get(id);
    let drag=null,moved=false;
    const card=action('',()=>{
      if(moved){moved=false;return}
      focusOn(id);
    },'wl-node');
    card.setAttribute('aria-label','Focus on '+name);card.setAttribute('aria-pressed',String(focus===id));
    card.title='Focus on '+name+' · Drag to rearrange';
    const top=element('span','wl-label'),counts=element('span','wl-counts');
    const iconBox=element('span','wl-symbol');iconBox.innerHTML=icon('Sheet');
    top.append(iconBox,element('strong','',name));
    counts.append(element('span','',inputs+' in'),element('span','',outputs+' out'));
    if(node.members>1){
      const mutual=element('span','wl-mutual');mutual.innerHTML=icon('ArrowRightLeft');
      mutual.title='Mutual sheet links';counts.append(mutual);
    }
    card.append(top,counts);
    card.style.width=width+'px';card.style.height=height+'px';
    place(card,pos);buttons.set(id,card);board.append(card);
    card.onpointerdown=e=>{
      moved=false;
      if(e.button!==0||!e.isPrimary||e.pointerType==='touch')return;
      drag={x:e.clientX,y:e.clientY,left:pos.x,top:pos.y};
      card.setPointerCapture(e.pointerId);
    };
    card.onkeydown=()=>{moved=false};
    card.onpointermove=e=>{
      if(!drag||!card.hasPointerCapture(e.pointerId))return;
      const dx=e.clientX-drag.x,dy=e.clientY-drag.y;
      if(!moved&&Math.hypot(dx,dy)<4)return;
      moved=true;
      pos.x=Math.min(w-width/2-5,Math.max(width/2+5,drag.left+dx));
      pos.y=Math.min(h-height/2-5,Math.max(height/2+5,drag.top+dy));
      place(card,pos);
      for(const edge of shown)if(edge.from===id||edge.to===id)route(edge);
    };
    card.onlostpointercapture=()=>{drag=null};
  }
  function mark(edge){
    for(const [key,{row}] of lines){
      const selected=edge?.key===key;
      row.classList.toggle('wl-current',selected);
      if(selected)svg.append(row);
    }
    for(const [id,btn] of buttons){
      btn.classList.toggle('wl-from',id===edge?.from);
      btn.classList.toggle('wl-to',id===edge?.to);
    }
  }
  return {frame,mark,compact,drawn:shown.length,cards:cards.length,center:()=>{
    if(focus==null){
      if(frame.scrollWidth<=frame.clientWidth+2*pad)frame.scrollLeft=(frame.scrollWidth-frame.clientWidth)/2;
      return;
    }
    const point=positions.get(focus);
    frame.scrollLeft=point.x-frame.clientWidth/2;
    frame.scrollTop=point.y-frame.clientHeight/2;
  }};
}
