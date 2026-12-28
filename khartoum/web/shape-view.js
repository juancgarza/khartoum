"use strict";
let gradientIndex=0;
function shapeSVG(p){
  const w=p.width,h=p.height,line=shapeLine(p.kind);
  const node=(tag,attrs={})=>{
    const el=document.createElementNS('http://www.w3.org/2000/svg',tag);
    for(const [k,v] of Object.entries(attrs))if(v!=null)el.setAttribute(k,String(v));
    return el;
  };
  const svg=node('svg',{width:w,height:h,viewBox:'0 0 '+w+' '+h,preserveAspectRatio:'none','aria-hidden':'true'});
  const dash=({dot:[1,2],dash:[4,3],dashDot:[4,2,1,2],lgDash:[8,4]})[p.dash];
  const path=node('path',{d:shapeGeometry(p.kind,w,h),fill:line?'none':p.fill||'none',
    'fill-opacity':p.opacity,stroke:p.line||'none','stroke-width':p.weight,'stroke-opacity':p.lineOpacity,
    'stroke-linejoin':'round','stroke-linecap':p.dash==='dot'?'round':'butt',
    'stroke-dasharray':dash?.map(n=>n*p.weight).join(' ')});
  if(!line&&p.gradient){
    const {angle,scaled,stops}=p.gradient;
    const radians=angle*Math.PI/180;
    let dx=Math.cos(radians),dy=Math.sin(radians);
    if(scaled){dx/=w;dy/=h;const k=Math.hypot(dx,dy);dx/=k;dy/=k}
    const length=(Math.abs(dx)*w+Math.abs(dy)*h)/2;
    const id='shape-gradient-'+(++gradientIndex),defs=node('defs');
    const paint=node('linearGradient',{id,gradientUnits:'userSpaceOnUse',
      x1:w/2-dx*length,x2:w/2+dx*length,y1:h/2-dy*length,y2:h/2+dy*length});
    for(const s of stops)paint.append(node('stop',{offset:s.at,'stop-color':s.color,'stop-opacity':s.alpha}));
    defs.append(paint);svg.append(defs);path.setAttribute('fill','url(#'+id+')');
  }
  svg.append(path);
  // Use explicit arrowheads rather than document-global marker IDs. A sheet
  // can contain hundreds of drawings and be repeated on multiple print pages.
  if(line&&p.line&&p.weight)for(const tail of [true,false]){
    const tip=tail?p.tail:p.head;
    if(tip==='none')continue;
    const theta=p.kind==='bentConnector2'?(tail?90:0):p.kind==='bentConnector3'||p.kind==='curvedConnector3'?0:
      Math.atan2(h,w)*180/Math.PI;
    const size=Math.max(4,Math.min(5+p.weight*2,Math.hypot(w,h)*.35));
    const arrow=node('g',{transform:'translate('+(tail?w:0)+' '+(tail?h:0)+') rotate('+(theta+(tail?0:180))+') scale('+size+')',
      opacity:p.lineOpacity,fill:p.line,stroke:p.line,'stroke-width':.08,'stroke-linejoin':'round'});
    switch(tip){
      case 'arrow':arrow.append(node('path',{d:'M-1 -.57 L0 0 L-1 .57',fill:'none','stroke-width':Math.max(.15,p.weight/size)}));break;
      case 'oval':arrow.append(node('circle',{cx:-.44,cy:0,r:.44}));break;
      case 'diamond':arrow.append(node('path',{d:'M0 0 L-.55 -.46 L-1.1 0 L-.55 .46 Z'}));break;
      default:arrow.append(node('path',{d:'M0 0 L-1 -.54 '+(tip==='stealth'?'L-.72 0 ':'')+'L-1 .54 Z'}));
    }
    svg.append(arrow);
  }
  svg.style.transform='scale('+(p.flipX?-1:1)+','+(p.flipY?-1:1)+')';
  return svg;
}
function shapeContent(p,index=book.index){
  const body=element('div','shape-content');
  const label=shapeText(p,index);
  body.title=p.alt||label||p.name;
  body.style.transform='rotate('+(p.angle||0)+'deg)';
  body.append(shapeSVG(p));
  if(label){
    const text=element('div','shape-text'),inner=element('span','',label);
    const callout=p.kind.endsWith('Callout');
    Object.assign(text.style,{fontSize:p.size+'px',fontStyle:p.italic?'italic':'normal',fontWeight:p.bold?'700':'400',
      textAlign:p.align,color:p.ink,
      justifyContent:({top:'flex-start',center:'center',bottom:'flex-end'})[p.vertical],bottom:callout?'20%':'0'});
    if(p.direction&&p.direction!=='horz'){
      text.style.writingMode='vertical-rl';
      if(p.direction==='vert270')text.style.transform='rotate(180deg)';
      text.style.textOrientation=p.direction==='wordArtVert'?'upright':p.direction==='eaVert'?'mixed':'sideways';
      inner.style.maxWidth='100%';
    }
    if(p.font)text.style.fontFamily=p.font;
    const runs=!p.link&&p.runs;
    if(runs||p.underline||p.strike)paintTextRuns(inner,label,runs||[{end:label.length,style:{}}],p,true);
    const wide=['ellipse','diamond','flowChartDecision','hexagon','flowChartDocument','flowChartTerminator','flowChartInputOutput','parallelogram'].includes(p.kind);
    text.style.paddingInline=Math.min(p.width*.2,wide?Math.max(7,p.width*.13):7)+'px';
    text.append(inner);body.append(text);
  }
  return body;
}
function renderShape(p,index,paper=false){
  const body=shapeContent(p),el=objectFrame('shape',p,index,shapePanel,body,paper);
  if(!paper){
    body.onpointerdown=e=>{if(!isRestricted(current(),'objects'))pictureDrag(e,el,index,'shapes')};
    el.ondblclick=e=>{
      if(e.target.closest('button,.object-size'))return;
      e.preventDefault();e.stopPropagation();attempt(()=>shapePanel(index));
    };
  }
  return el;
}
