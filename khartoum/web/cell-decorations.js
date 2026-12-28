"use strict";
const fillPatterns=[
  ['','Solid'],['lightGray','Light gray'],['mediumGray','Medium gray'],['darkGray','Dark gray'],
  ['gray0625','6.25% gray'],['gray125','12.5% gray'],['lightHorizontal','Thin horizontal stripes'],
  ['darkHorizontal','Horizontal stripes'],['lightVertical','Thin vertical stripes'],['darkVertical','Vertical stripes'],
  ['lightDown','Thin descending stripes'],['darkDown','Descending stripes'],['lightUp','Thin ascending stripes'],
  ['darkUp','Ascending stripes'],['lightGrid','Fine grid'],['darkGrid','Grid'],['lightTrellis','Fine diagonal grid'],
  ['darkTrellis','Diagonal grid']
];
const lineStyles=[['thin','Thin'],['medium','Medium'],['thick','Thick'],['double','Double'],['hair','Hairline'],
  ['dotted','Dotted'],['dashed','Dashed'],['mediumDashed','Medium dashed'],['dashDot','Dash-dot'],
  ['mediumDashDot','Medium dash-dot'],['dashDotDot','Dash-dot-dot'],['mediumDashDotDot','Medium dash-dot-dot'],
  ['slantDashDot','Slanted dash-dot']];
const strokeDashes={dotted:'1 2',dashed:'5 3',mediumDashed:'8 4',dashDot:'5 2 1 2',
  mediumDashDot:'8 3 2 3',dashDotDot:'5 2 1 2 1 2',mediumDashDotDot:'8 3 2 3 2 3',slantDashDot:'6 2 2 2'};
function patternedFill(style,st){
  const kind=st.fillPattern;
  const color=/^#[a-f0-9]{6}$/i.test(st.patternColor)?st.patternColor:'#000000';
  if(kind.includes('Gray')||kind.startsWith('gray')){
    const percent={lightGray:25,mediumGray:50,darkGray:75,gray0625:6.25,gray125:12.5}[kind]||0;
    const mix='color-mix(in srgb, '+color+' '+percent+'%, transparent)';
    style.backgroundImage='linear-gradient('+mix+','+mix+')';
    return;
  }
  const w=kind.startsWith('light')?1:2;
  const angles=kind.endsWith('Grid')?[0,90]:kind.endsWith('Trellis')?[45,-45]:
    [kind.endsWith('Horizontal')?0:kind.endsWith('Vertical')?90:kind.endsWith('Up')?-45:45];
  style.backgroundImage=angles.map(angle=>'repeating-linear-gradient('+angle+'deg,'+color+' 0 '+w+'px,transparent '+w+'px 7px)').join(',');
}
function decoratedStroke(side,edge){
  return side==='diagonal'||edge.style==='double'||edge.style==='hair'||Object.hasOwn(strokeDashes,edge.style);
}
function cellDecorations(cell,st){
  if(st.fillPattern&&!st.bar)patternedFill(cell.style,st);
  if(!st.edges)return;
  let layer;
  const ns='http://www.w3.org/2000/svg';
  for(const [side,edge] of Object.entries(st.edges)){
    if(!edge||!decoratedStroke(side,edge))continue;
    if(!layer){
      layer=document.createElementNS(ns,'svg');
      layer.setAttribute('class','cell-lines');layer.setAttribute('aria-hidden','true');
      cell.append(layer);
    }
    const wide=String(edge.style).startsWith('medium');
    const width=wide?2:edge.style==='hair'?0.5:edge.style==='thick'?3:1;
    const line=(x1,y1,x2,y2,dx=0,dy=0)=>{
      const el=document.createElementNS(ns,'line');
      const stroke=/^#[a-f0-9]{6}$/i.test(edge.color)?edge.color:'#697d75';
      for(const [k,v] of Object.entries({x1,y1,x2,y2,stroke,'stroke-width':width}))el.setAttribute(k,v);
      if(dx||dy)el.setAttribute('transform','translate('+dx+' '+dy+')');
      if(strokeDashes[edge.style])el.setAttribute('stroke-dasharray',strokeDashes[edge.style]);
      layer.append(el);
    };
    if(side==='diagonal'){
      if(edge.up)line(0,'100%','100%',0);
      if(edge.down)line(0,0,'100%','100%');
      continue;
    }
    for(const offset of edge.style==='double'?[.5,2.5]:[width/2]){
      if(side==='top')line(0,0,'100%',0,0,offset);
      if(side==='bottom')line(0,'100%','100%','100%',0,-offset);
      if(side==='left')line(0,0,0,'100%',offset);
      if(side==='right')line('100%',0,'100%','100%',-offset);
    }
  }
}
