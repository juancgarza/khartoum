"use strict";
function drawRadar(p,series,cats,frame){
  const {w,h,top,el,tick,trim,fmt,hint}=frame;
  const n=cats.length,r=Math.max(14,Math.min((w-118)/2,(h-top-42)/2)),cx=w/2,cy=(top+h)/2;
  const {low,high,ticks,step}=chartScale(series.flatMap(s=>s.data));
  const point=(j,d)=>[cx+d*Math.sin(2*Math.PI*j/n),cy-d*Math.cos(2*Math.PI*j/n)];
  const radius=value=>r*(value-low)/(high-low);
  const polygon=data=>data.map((v,i)=>point(i,radius(v??0)).join(',')).join(' ');
  for(let k=1;k<=ticks;k++){
    const value=low+k*step;
    el('polygon',{points:polygon(seq(n).map(()=>value)),fill:'none',stroke:'#e2dfe0'});
    if(r/ticks>16)tick(cx-6,cy-radius(value)+9,fmt(value),'end',{'font-size':9});
  }
  for(const [i,label] of cats.entries()){
    const [x2,y2]=point(i,r);
    el('line',{x1:cx,y1:cy,x2,y2,stroke:'#e2dfe0'});
    if(i%Math.max(1,Math.ceil(n/16)))continue;
    const [x,y]=point(i,r+10),align=Math.abs(x-cx)<4?'middle':x<cx?'end':'start';
    const t=tick(x,y+3,trim(label,Math.max(5,Math.floor((w/2-r-12)/6))),align,{class:'category'});
    hint(t,label);
  }
  for(const {name,color,data} of series){
    el('polygon',{points:polygon(data),fill:p.kind==='filledRadar'?color:'none','fill-opacity':.22,stroke:color,'stroke-width':2});
    data.forEach((v,i)=>{
      if(v==null)return;
      const [x,y]=point(i,radius(v));
      const node=el('circle',{cx:x,cy:y,r:3,fill:color,stroke:'white','stroke-width':.75});
      hint(node,name+' · '+cats[i]+' · '+fmt(v));
      if(p.labels&&n*series.length<=24)tick(x,y-6,fmt(v));
    });
  }
}
function drawStock(series,cats,screen,at,slots,frame){
  const {el,fmt,hint,tick,labels}=frame;
  const bars=series.length===4;
  for(let j=0;j<cats.length;j++){
    const values=series.map(s=>s.data[j]);
    if(!values.every(Number.isFinite))continue;
    const [open,high,low,close]=bars?values:[null,...values];
    const x=at(j),width=Math.min(26,slots*.6);
    const color=open==null?series[2].color:series[close>=open?1:2].color;
    const group=el('g',{class:'stock-mark',stroke:color});
    hint(group,cats[j]+' · '+series.map((s,k)=>s.name+' '+fmt(values[k])).join(' · '));
    el('line',{x1:x,x2:x,y1:screen(low),y2:screen(high),'stroke-width':1.5},null,group);
    if(open!=null)
      el('rect',{x:x-width/2,y:Math.min(screen(open),screen(close)),width,height:Math.max(1,Math.abs(screen(close)-screen(open))),fill:color},null,group);
    else el('line',{x1:x,x2:x+width/2,y1:screen(close),y2:screen(close),'stroke-width':2.4},null,group);
    if(labels&&cats.length<24)tick(x,screen(high)-6,fmt(close));
  }
}
// Draw each parent once across consecutive children. Cache labels remain
// full-length even when a small preview only has room for a shortened tick.
function groupedCategoryAxis(data,frame,{bars,levels,band,at,slots,left,bottom}){
  const {tick,trim,hint,el}=frame,{paths,categories}=data;
  const separator=(x1,y1,x2,y2)=>el('line',{x1,y1,x2,y2,stroke:'#ccd3d7','stroke-width':.8});
  const leaf=levels-1;
  const stride=Math.max(1,Math.ceil((bars?15:25)/slots));
  for(let j=leaf;j>=0;j--){
    const layer=leaf-j;
    let end=0;
    while(end<paths.length){
      const start=end++,path=paths[start],name=path[j];
      if(j===leaf&&start%stride)continue;
      if(j<leaf)while(end<paths.length&&path.slice(0,j+1).every((v,i)=>v===paths[end][i]))end++;
      if(!name)continue;
      const low=at(start)-slots/2,high=at(end-1)+slots/2;
      const size=high-low;
      if(j!==leaf&&(bars?size<14:size<20))continue;
      const mid=(low+high)/2;
      const room=bars?band:(j===leaf?slots*stride:size);
      const text=trim(name,Math.max(2,Math.floor((room-8)/7)));
      const attrs={class:j===leaf?'category':'category-parent','font-size':10,'font-weight':j===leaf?400:600};
      const label=bars?tick(left-band*(layer+.5),mid+3,text,'middle',attrs):
        tick(mid,bottom+15+layer*band,text,'middle',attrs);
      hint(label,j===leaf?categories[start]:path.slice(0,j+1).join(' / '));
      if(!layer)continue;
      if(bars){
        const x=left-layer*band;
        separator(x,low,x,high);
        if(start)separator(x,low,x-band,low);
      }else{
        const y=bottom+3+layer*band;
        separator(low,y,high,y);
        if(start)separator(low,y,low,y+band);
      }
    }
  }
}
// Reserve the other series' point markers before placing labels. The SVG
// also renders off-DOM in exports, so avoid layout-dependent getBBox calls.
function placePointLabels(labels,{tick},left,top,right,bottom){
  if(!labels.length)return;
  const measure=document.createElement('canvas').getContext('2d');
  measure.font='10px system-ui, Arial, sans-serif';
  const occupied=labels.map(({x,y,r})=>[x-r-1,y-r-1,x+r+1,y+r+1]);
  const clamp=(v,l,h)=>Math.min(h,Math.max(l,v));
  for(const {x,y,r,text,color,title,above} of labels){
    const w=Math.ceil(measure.measureText(text).width/2)+2,offset=r+8;
    let best,cost=Infinity;
    const sign=above?-1:1;
    for(const [dx,dy] of [[0,sign*offset],[0,-sign*offset],[offset+w-4,0],[-offset-w+4,0],
      [w+4,sign*offset],[-w-4,sign*offset],[w+4,-sign*offset],[-w-4,-sign*offset],[0,sign*(offset+16)],[0,-sign*(offset+16)]]){
      const cx=clamp(x+dx,left+w,right-w),cy=clamp(y+dy,top+7,bottom-7);
      const area=[cx-w,cy-7,cx+w,cy+7];
      let score=Math.hypot(cx-x,cy-y);
      for(const [l,t,a,b] of occupied){
        const width=Math.min(area[2],a)-Math.max(area[0],l),height=Math.min(area[3],b)-Math.max(area[1],t);
        if(width>0&&height>0)score+=100+width*height;
      }
      if(score<cost){cost=score;best={cx,cy,area}}
      if(cost<=offset+.01)break;
    }
    occupied.push(best.area);
    const t=tick(best.cx,best.cy+3.5,text,'middle',{class:'point-label','font-size':10,fill:color,
      stroke:'#fff','stroke-width':2.6,'paint-order':'stroke','stroke-linejoin':'round'});
    t.setAttribute('aria-label',title);
  }
}
function drawPlotAxes(p,data,frame){
  const {series,categories:cats,xData}=data;
  const {w,h,el,tick,trim,fmt,hint,line,projection,interval}=frame;
  const {family,stack,percent}=chartKind(p.kind);
  if(family==='radar')return drawRadar(p,series,cats,frame);
  const bars=family==='bar',scatter=xyPlot(p),bubble=family==='bubble',stock=family==='stock';
  const config=comboSeries(p,series.length);
  const secondary=config.some(o=>o.secondary);
  const levels=p.categoryLevels||1;
  const grouped=levels>1&&data.paths?.length===cats.length&&
    (bars?levels*48<w*.48:levels*17<h*.38);
  const band=bars?Math.min(90,Math.floor(w*.46/levels)):17;
  const left=(bars?grouped?levels*band+6:Math.min(135,Math.max(55,w*.22)):60)+(p.yTitle?14:0);
  const right=w-(secondary?58+(p.secondaryTitle?15:0):22);
  const bottom=h-32-(p.xTitle?17:0)-(grouped&&!bars?(levels-1)*band:0);
  const top=frame.top+(p.labels?12:5),n=cats.length;
  const fitted=series.flatMap(g=>g.analysis?.points?.map(p=>p[0])||[]);
  const xs=xData.filter(Number.isFinite);
  const first=Math.min(...xs,...fitted),last=Math.max(...xs,...fitted);
  const slots=(bars?bottom-top:right-left)/Math.max(1,last-first+1);
  const at=i=>(bars?top:left)+(i+1.5-first)*slots;
  const offset=(text,x,y,rotation)=>tick(x,y,trim(text,Math.max(7,Math.floor((rotation?bottom-top:right-left)/7))),'middle',
    {class:'axis-title',transform:rotation?'rotate('+rotation+' '+x+' '+y+')':null,'font-weight':600});
  if(p.xTitle)offset(p.xTitle,(left+right)/2,h-8);
  if(p.yTitle)offset(p.yTitle,14,(top+bottom)/2,-90);
  if(secondary&&p.secondaryTitle)offset(p.secondaryTitle,w-10,(top+bottom)/2,90);
  const stackPoints=stack?stackedData(series,n,percent):null;
  function scale(second){
    const ids=seq(series.length).filter(i=>!!config[i].secondary===second);
    const vals=ids.flatMap(i=>{
      const g=series[i],a=g.analysis;
      const base=stackPoints?.[i].end||g.data;
      if(!a)return base;
      return base.concat(a.errors?.flat()||[],a.points?.map(v=>v[1])||[]);
    });
    const {low,high,step,ticks}=chartScale(vals,projection||stock||bubble);
    const screen=v=>{
      const f=Math.min(1,Math.max(0,(v-low)/(high-low)));
      return bars?left+(right-left)*f:bottom-(bottom-top)*f;
    };
    const pct=percent||ids.length&&ids.every(j=>series[j].percent);
    for(let j=0;j<=ticks;j++){
      const v=low+j*step,z=screen(v),text=pct?fmt(v*100)+'%':fmt(v);
      if(second)tick(right+8,z+3,text,'start',{class:'secondary-axis'});
      else if(bars){line(z,top,z,bottom,v===0);tick(z,bottom+19,text)}
      else {line(left,z,right,z,v===0);tick(left-9,z+3,text,'end')}
    }
    return screen;
  }
  const primary=scale(false),other=secondary?scale(true):null;
  const pad=bubble?Math.min(30,(right-left)*.1):0;
  const project=x=>scatter?(first===last?(left+right)/2:left+pad+(x-first)/(last-first)*(right-left-2*pad)):at(x-1);
  const sharedPos=i=>project(xData[i]);
  if(scatter){
    const count=first===last?0:Math.min(6,Math.floor((right-left)/55));
    for(let i=0;i<=count;i++){
      const ratio=count?i/count:.5;
      tick(left+pad+ratio*(right-left-2*pad),bottom+19,fmt(first+ratio*(last-first)));
    }
  }else if(grouped){
    groupedCategoryAxis(data,frame,{bars,levels,band,at,slots,left,bottom});
  }else{
    const stride=Math.max(1,Math.ceil((bars?18:62)/slots));
    for(let i=0;i<n;i+=stride){
      const label=trim(cats[i],bars?Math.floor((left-16)/6.8):Math.min(18,Math.max(5,Math.floor(slots*stride/7))));
      const t=bars?tick(left-8,at(i)+3,label,'end'):tick(at(i),bottom+19,label);
      t.setAttribute('class','category');hint(t,cats[i]);
    }
  }
  if(stock)return drawStock(series,cats,primary,at,slots,{...frame,labels:p.labels});
  if(interval){
    const lower=series[2].data,upper=series[3].data;
    let from=0;
    while(from<n){
      if(!Number.isFinite(lower[from])||!Number.isFinite(upper[from])){from++;continue}
      let to=from;
      while(to+1<n&&Number.isFinite(lower[to+1])&&Number.isFinite(upper[to+1]))to++;
      const span=seq(to-from+1).map(i=>from+i);
      const points=span.map(i=>sharedPos(i)+','+primary(upper[i])).concat(span.reverse().map(i=>sharedPos(i)+','+primary(lower[i])));
      el('polygon',{class:'forecast-interval',points:points.join(' '),fill:'#e95777','fill-opacity':.17});
      from=to+1;
    }
  }
  if(projection){
    const start=series[1].data.findIndex(Number.isFinite);
    if(start>=0)el('line',{x1:sharedPos(start),x2:sharedPos(start),y1:top,y2:bottom,stroke:'#ad93a1','stroke-dasharray':'3 4'});
  }
  const labels=[];
  const columns=seq(series.length).filter(i=>['bar','column'].includes(config[i].kind));
  const largest=bubble?Math.max(0,...series.flatMap(s=>s.sizes).filter(Number.isFinite)):0;
  const order=seq(series.length);
  // Always draw the lines above areas and columns, regardless of the order
  // of the columns in the source sheet.
  const depth=({kind})=>kind==='line'?2:kind==='area'?0:1;
  if(p.kind==='combo')order.sort((a,b)=>depth(config[a])-depth(config[b]));
  for(const k of order){
    const {data:raw,name,color,sizes,analysis}=series[k],{kind,secondary}=config[k];
    const screen=secondary?other:primary;
    const points=stackPoints?.[k].end||raw,starts=stackPoints?.[k].start;
    const positions=series[k].xData||xData;
    const xPos=i=>project(positions[i]);
    const continuous=kind==='line'||kind==='area'||!!p.connect;
    if(continuous){
      let segment=[];
      const draw=()=>{
        if(!segment.length)return;
        const coords=segment.map(i=>xPos(i)+','+screen(points[i]));
        if(kind==='area'){
          const base=segment.slice().reverse().map(i=>xPos(i)+','+screen(starts?.[i]??0));
          el('polygon',{points:coords.concat(base).join(' '),fill:color,'fill-opacity':stack?.65:.17});
        }
        const bound=interval&&k>1;
        if(p.connect==='smooth')el('path',{class:'smooth-scatter',d:smoothPlotPath(segment.map(i=>[xPos(i),screen(points[i])])),
          stroke:color,fill:'none','stroke-width':2.25});
        else el('polyline',{points:coords.join(' '),stroke:color,fill:'none','stroke-width':bound?1:2.25,
          'stroke-dasharray':bound?'4 3':null,'stroke-linejoin':'round'});
        segment=[];
      };
      points.forEach((v,i)=>{if(v===null||positions[i]==null)draw();else segment.push(i)});
      draw();
    }
    points.forEach((v,i)=>{
      if(v==null||positions[i]==null)return;
      const x=xPos(i);let mark,lx=x,ly=screen(v)+(v<0?14:-7);
      if(scatter||continuous){
        if(n>600&&!scatter||interval&&k>1||bubble&&!(sizes[i]>0))return;
        const radius=bubble?Math.min(30,(bottom-top)*.14)*Math.sqrt(sizes[i]/largest):n>300?1.7:projection&&n>20?2.65:3.6;
        mark=el('circle',{cx:x,cy:screen(v),opacity:p.markers===false?0:1,r:radius,fill:color,stroke:'white','stroke-width':.8,'fill-opacity':bubble?.54:scatter?.8:1});
      }else{
        const group=stack?1:columns.length,size=slots*.76/group,
          center=at(i)-slots*.38+size*((stack?0:columns.indexOf(k))+.5);
        const start=starts?.[i]??0;
        const sizeVal=Math.abs(screen(v)-screen(start)),origin=Math.min(screen(start),screen(v));
        if(bars){lx=stack?origin+sizeVal/2:screen(v)+(v<0?-5:5);ly=center+3}
        else{lx=center;if(stack)ly=origin+sizeVal/2+3}
        mark=el('rect',{x:bars?origin:center-size*.46,y:bars?center-size*.46:origin,
          width:bars?sizeVal:Math.max(.2,size*.92),height:bars?Math.max(.2,size*.92):sizeVal,fill:color,rx:stack?0:Math.min(3,size*.15)});
      }
      const error=analysis?.errors?.[i];
      if(error?.every(Number.isFinite)){
        const a=screen(error[0]),b=screen(error[1]);
        const z=continuous||scatter?x:bars?ly-3:lx;
        const caps=analysis.caps?Math.max(2,Math.min(4,slots*.22)):0;
        const d=bars?'M'+a+','+z+'H'+b+'M'+a+','+(z-caps)+'v'+2*caps+'M'+b+','+(z-caps)+'v'+2*caps:
          'M'+z+','+a+'V'+b+'M'+(z-caps)+','+a+'h'+2*caps+'M'+(z-caps)+','+b+'h'+2*caps;
        hint(el('path',{class:'plot-error',d,stroke:'#443d41','stroke-width':1.15,fill:'none'}),error.map(fmt).join(' – '));
      }
      let pointLabel=name+' · '+(series[k].categories||cats)[i]+' · '+raw[i].toLocaleString('en-US',{maximumFractionDigits:9});
      if(bubble)pointLabel+=' · size '+fmt(sizes[i]);
      if(interval&&k===1&&series[2].data[i]!=null)pointLabel+=' ('+[series[2].data[i],series[3].data[i]].map(fmt).join(' – ')+')';
      hint(mark,pointLabel);
      if(p.labels&&(p.pairs?n:n*series.length)<=36){
        const text=percent?fmt((v-starts[i])*100)+'%':series[k].percent?fmt(raw[i]*100)+'%':fmt(raw[i]);
        if(scatter||continuous)labels.push({x,y:screen(v),r:+mark.getAttribute('r'),text,above:v>=0,
          color:'#324c42',title:pointLabel});
        else tick(lx,ly,text,bars&&!stack?v<0?'end':'start':'middle',{'font-size':10,fill:stack?'white':'#324c42'});
      }
    });
    if(analysis?.points?.length){
      const coords=analysis.points.map(([x,y])=>bars?[screen(y),project(x)]:[project(x),screen(y)]);
      hint(el('polyline',{class:'plot-trend',points:coords.map(pt=>pt.join(',')).join(' '),fill:'none',stroke:color,
        'stroke-width':2,'stroke-dasharray':'6 4','stroke-linecap':'round'}),name+' · '+(analysis.caption||'Trend'));
    }
  }
  placePointLabels(labels,frame,left,frame.top-1,right,bottom);
}
