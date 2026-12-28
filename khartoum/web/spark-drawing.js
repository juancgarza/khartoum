"use strict";
// Keep both extremes per horizontal pixel when zoomed out so a spike in
// a long series does not disappear just because its samples were skipped.
function sparkSamples(pts,width){
  if(pts.length<=width*3)return seq(pts.length);
  const shown=[],step=Math.ceil(pts.length/width);
  for(let i=0;i<pts.length;i+=step){
    let low=i,high=i,blank=-1;
    for(let j=i;j<Math.min(i+step,pts.length);j++){
      const n=pts[j].n;
      if(n==null){blank=j;continue}
      if(pts[low].n==null||pts[low].n>n)low=j;
      if(pts[high].n==null||pts[high].n<n)high=j;
    }
    shown.push(...new Set([i,low,high,blank,Math.min(i+step,pts.length)-1].filter(n=>n>=0).sort((a,b)=>a-b)));
  }
  return shown;
}
function sparkSVG(g,item,width=160,height=36){
  const w=Math.max(8,Math.round(width)),h=Math.max(8,Math.round(height));
  const ns='http://www.w3.org/2000/svg',svg=document.createElementNS(ns,'svg');
  svg.setAttribute('viewBox','0 0 '+w+' '+h);
  svg.setAttribute('preserveAspectRatio','none');
  svg.setAttribute('role','img');
  svg.classList.add('spark-drawing');
  svg.dataset.type=g.kind;
  function append(tag,attrs){
    const el=document.createElementNS(ns,tag);
    for(const [k,v] of Object.entries(attrs))el.setAttribute(k,v);
    svg.append(el);return el;
  }
  const stats=sparkStats(g),data=stats.series.get(item),{pts,low,high}=data;
  const label=sparkTypes.find(([k])=>k===g.kind)[1]+' sparkline · '+item.data;
  svg.setAttribute('aria-label',label+(Number.isFinite(low)?' · Low '+low+' · High '+high:' · No numeric points'));
  if(!Number.isFinite(low))return svg;
  const [min,max]=sparkBounds(g,stats,data);
  const line=g.kind==='line',binary=g.kind==='stacked',colors=g.colors;
  const weight=Math.min(h/2,g.weight*4/3),radius=Math.min(h/7,Math.max(1.8,weight*1.35));
  const pad=Math.max(1,line?radius+1:1.5);
  const left=(line?pad:0),span=w-left*2;
  const first=pts.findIndex(p=>p.n!=null),last=pts.findLastIndex(p=>p.n!=null);
  const start=pts[0].date,end=pts.at(-1).date;
  let step=Infinity;
  if(g.dates)for(let j=1;j<pts.length;j++){
    const diff=pts[j].date-pts[j-1].date;
    if(diff>0)step=Math.min(step,diff);
  }
  const slot=g.dates&&Number.isFinite(step)?step:1;
  const unit=span/((end-start+(line?0:slot))||1);
  const bar=Math.max(.6,Math.min(w*.68,slot*unit*.73));
  const y=n=>h-pad-((binary?Math.sign(n):n)-min)/(max-min)*(h-pad*2);
  const zero=Math.max(pad,Math.min(h-pad,y(0)));
  const fmt=v=>Math.round(Math.max(-1e5,Math.min(1e5,v))*100)/100;
  const commands=[],markers=[],bars=new Map();
  let move=true;
  for(const i of sparkSamples(pts,Math.min(4096,w))){
    const {n,date}=pts[i];
    if(n==null){if(g.blanks!=='span')move=true;continue}
    const pos=start===end?w/2:left+(date-start+(line?0:slot/2))*unit;
    const x=fmt(g.rightToLeft?w-pos:pos),cy=fmt(y(n));
    const highlight=g.last&&i===last?'last':g.first&&i===first?'first':g.high&&n===high?'high':
      g.low&&n===low?'low':g.negative&&n<0?'negative':line&&g.markers?'markers':null;
    if(line){
      commands.push((move?'M':'L')+x+' '+cy);
      if(highlight||first===last)markers.push({cx:x,cy,r:fmt(radius),fill:colors[highlight||'series']});
      move=false;
    }else if(cy!==fmt(zero)&&n!==0){
      const color=colors[highlight||'series'];
      if(!bars.has(color))bars.set(color,[]);
      bars.get(color).push('M'+fmt(x-bar/2)+' '+fmt(zero)+'V'+cy+'h'+fmt(bar)+'V'+fmt(zero)+'Z');
    }
  }
  if(g.displayXAxis&&min<=0&&max>=0)append('line',{x1:0,x2:w,y1:fmt(zero),y2:fmt(zero),stroke:colors.axis,'stroke-width':1});
  if(line){
    append('path',{d:commands.join(''),fill:'none',stroke:colors.series,'stroke-linecap':'round',
      'stroke-linejoin':'round','stroke-width':fmt(weight)});
    for(const marker of markers)append('circle',marker);
  }else for(const [fill,parts] of bars)append('path',{d:parts.join(''),fill});
  return svg;
}
function paintSpark(td,x,y,printing){
  const spark=sparkAt(x,y);
  if(!spark)return;
  try{
    const w=printing?.w||gridState.x?.size(x),h=printing?.h||gridState.y?.size(y);
    const svg=sparkSVG(spark.group,spark.item,w,h);
    td.title=[td.title,svg.getAttribute('aria-label')].filter(Boolean).join('\n');
    td.classList.add('with-spark');
    td.prepend(svg);
  }catch(e){
    td.title=e.message;
  }
}
