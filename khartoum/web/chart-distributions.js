"use strict";
// Geometry and text use the same SVG elements for the grid, preview,
// downloads, and print. Each visible mark carries a full-precision tooltip.
function modernKey(p,items,f){
  if(!p.legend||!items.length)return;
  let x=18;
  const {w,tick,hint,el,trim,top}=f;
  for(const [i,[name,color]] of items.entries()){
    const label=trim(name,Math.max(6,Math.min(24,Math.floor((w-36)/items.length/6.1)-5)));
    const width=label.length*6.1+27;
    if(x+width>w-8){
      if(x<w-34)tick(x,top+4,'+'+(items.length-i),'start');
      break;
    }
    el('rect',{x,y:top-5,width:10,height:10,rx:2,fill:color});
    hint(tick(x+15,top+4,label,'start',{'font-size':10}),name);
    x+=width;
  }
  f.top+=18;
}
function modernAxes(p,f,values,items,pareto=false,fit=false){
  const {w,h,el,tick,hint,trim,fmt}=f;
  const left=w<350?42:52,right=w-(pareto?47:18),bottom=h-(p.xTitle?50:32),top=f.top+(p.labels?9:2)+(p.yTitle?14:0);
  const {low,high,step,ticks}=chartScale(values,fit);
  const y=v=>bottom-(bottom-top)*((v-low)/(high-low));
  const band=(right-left)/items.length,x=i=>left+band*(i+.5);
  const percentage=v=>bottom-(bottom-top)*v;
  const label=(v,xPos,yPos,align='end')=>tick(xPos,yPos+3,v,align,{'font-size':10});
  for(let i=0;i<=ticks;i++){
    const v=low+step*i,cy=y(v);
    const zero=Math.abs(v)<step*1e-8;
    el('line',{x1:left,x2:right,y1:cy,y2:cy,stroke:zero?'#a7a0a4':'#e8e5e6'});
    if(i%2===0||(bottom-top)/ticks>=13)label(trim(fmt(v),7),left-7,cy);
  }
  if(pareto)for(let i=0;i<=4;i++)label(i*25+'%',right+6,percentage(i/4),'start');
  const footprint=binPlot(p)?68:40,stride=Math.max(1,Math.ceil(footprint/band));
  const space=Math.min(right-left,stride*band);
  for(let i=0;i<items.length;i+=stride){
    const label=items[i].name,cx=Math.max(left+space*.35,Math.min(right-space*.35,x(i)));
    hint(tick(cx,bottom+18,trim(label,Math.max(2,Math.floor(space/6.4))),'middle',{'font-size':10}),label);
  }
  if(p.xTitle)tick((left+right)/2,h-9,trim(p.xTitle,Math.floor((right-left)/6)));
  if(p.yTitle)tick(left,top-9,trim(p.yTitle,Math.floor((right-left)/6)),'start',{'font-size':10});
  return {x,y,band,top,bottom,percentage};
}
function drawModernBars(p,data,f){
  const {fmt,el,tick,hint}=f,flow=p.kind==='waterfall',pareto=p.kind==='pareto',o=p.modern||{};
  const rows=flow?waterfallPoints(p,data):chartBins(p,data);
  if(!rows.length)throw RangeError('No numeric values to plot.');
  const series=data.series[0],colors=data.colors;
  const up=series.color,down=colors[2],total=colors[3],line=colors[3];
  const keys=flow?[['Increase',up],['Decrease',down],['Total',total]]:
    [[o.mode==='category'?series.name:'Frequency',up],...(pareto?[['Cumulative %',line]]:[])];
  modernKey(p,keys,f);
  const values=flow?rows.flatMap(r=>[r.start,r.end]):rows.map(r=>r.value);
  const {x,y,band,percentage}=modernAxes(p,f,values,rows,pareto);
  const width=band/(1+(o.gap??(flow ? .48 : 0))),points=[];
  for(const [i,r] of rows.entries()){
    const a=y(r.start??0),b=y(r.end??r.value),cx=x(i);
    const color=o.colors?.[r.index??i]||(r.total?total:flow&&r.value<0?down:up);
    if(flow&&i&&o.connectors!==false){
      const y1=y(rows[i-1].end);
      el('line',{class:'waterfall-link',x1:x(i-1)+width/2,y1,x2:cx-width/2,y2:y1,stroke:'#92898d','stroke-width':.9});
    }
    const mark=el('rect',{class:flow?'waterfall-column':'histogram-bin',x:cx-width/2,y:Math.min(a,b),
      width,height:Math.max(.4,Math.abs(a-b)),fill:color,stroke:!flow&&width>2?'white':undefined,'stroke-width':.7});
    hint(mark,r.name+' · '+r.value.toLocaleString('en-US',{maximumSignificantDigits:14})+
      (flow?' · Balance '+r.end.toLocaleString('en-US'):pareto?' · '+fmt(100*r.fraction)+'%':''));
    if(p.labels&&band>fmt(r.value).length*6+2)tick(cx,b+(b>a?12:-5),fmt(r.value),'middle',{'font-size':10,fill:'#30292d'});
    if(pareto)points.push([cx,percentage(Math.min(1,Math.max(0,r.fraction)))]);
  }
  if(pareto){
    el('polyline',{class:'pareto-line',points:points.map(pair=>pair.join(',')).join(' '),fill:'none',
      stroke:line,'stroke-linejoin':'round','stroke-width':2.5});
    points.forEach(([cx,cy],i)=>{
      if(band>8)hint(el('circle',{cx,cy,r:3.2,stroke:'#fff',fill:line}),rows[i].name+' · '+fmt(100*rows[i].fraction)+'%');
    });
  }
}
function drawFunnel(p,data,f){
  const {w,h,el,tick,trim,fmt,hint}=f,o=p.modern||{},s=data.series[0];
  const rows=s.data.map((v,i)=>({value:v,name:data.categories[i],index:data.indices[i]})).filter(r=>r.value>0);
  if(!rows.length)throw RangeError('Choose positive values for a funnel chart.');
  const high=Math.max(...rows.map(r=>r.value));
  const left=p.category?Math.min(140,Math.round(w*.29)):16,right=w-(p.labels?64:18),cx=(left+right)/2;
  if(p.legend&&p.title)modernKey(p,[[s.name,s.color]],f);
  const step=(h-f.top-14)/rows.length,bh=step/(1+(o.gap??.22));
  for(const [i,row] of rows.entries()){
    const y=f.top+step*(i+.5),width=(right-left)*(row.value/high);
    const fill=o.colors?.[row.index]||(o.vary?data.colors[i%data.colors.length]:s.color);
    const mark=el('rect',{class:'funnel-step',x:cx-width/2,y:y-bh/2,width,height:bh,fill,rx:Math.min(2,bh/3)});
    const caption=row.name+' · '+row.value.toLocaleString('en-US')+' · '+fmt(100*(row.value/high))+'% of largest';
    hint(mark,caption);
    if(i%Math.max(1,Math.ceil(13/step))===0){
      if(p.category)hint(tick(left-9,y+3,trim(row.name,Math.max(2,Math.floor((left-15)/6.6))),'end'),caption);
      if(p.labels)hint(tick(right+9,y+3,fmt(row.value),'start',{'font-weight':600}),caption);
    }
  }
}

function drawBoxPlot(p,data,f){
  const boxes=boxGroups(p,data),o=p.modern||{},{el,tick,hint,fmt}=f;
  if(!boxes.length)throw RangeError('No numeric observations to plot.');
  if(data.series.length>1&&p.category)modernKey(p,data.series.map(s=>[s.name,s.color]),f);
  const values=boxes.flatMap(b=>[b.min,b.max,...o.outliers===false?[]:b.outliers,
    ...o.meanMarker===false&&!o.meanLine?[]:[b.mean]]);
  const {x,y,band,top,bottom}=modernAxes(p,f,values,boxes,false,true);
  const w=band/(1+(o.gap??.7)),means=[];
  for(const [i,b] of boxes.entries()){
    const cx=x(i),left=cx-w/2,right=cx+w/2,fill=o.colors?.[i]||data.series[b.series].color;
    const caption=b.name+' · '+b.n+' observations · Whiskers '+fmt(b.min)+' to '+fmt(b.max)+
      ' · Q1 '+fmt(b.q1)+' · Median '+fmt(b.q2)+' · Q3 '+fmt(b.q3)+' · Mean '+fmt(b.mean);
    const line=(x1,y1,x2,y2,attrs={})=>el('line',{x1,y1,x2,y2,stroke:fill,'stroke-width':1.3,...attrs});
    for(const [q,v] of [[b.q1,b.min],[b.q3,b.max]]){
      line(cx,y(v),cx,y(q));line(cx-w*.23,y(v),cx+w*.23,y(v));
    }
    const mark=el('rect',{class:'quartile-box',x:left,y:y(b.q3),width:w,height:Math.max(.5,y(b.q1)-y(b.q3)),
      fill,'fill-opacity':.27,stroke:fill,'stroke-width':Math.min(w*.5,1.6)});
    hint(mark,caption);
    hint(line(left,y(b.q2),right,y(b.q2),{stroke:'#372e33','stroke-width':1.6}),caption);
    if(p.labels&&band>44){
      const cy=y(b.q2),label=fmt(b.q2);
      const pos=q=>[Math.abs(y(b.max)-cy),Math.abs(cy-y(b.min))].every(d=>d>q);
      const ty=w>label.length*6+8&&pos(13)?cy-4:y(b.max)-5;
      tick(cx,Math.max(top+1,Math.min(bottom-2,ty)),label,'middle',
        {'font-size':10,fill:'#251d23','font-weight':600,stroke:'#fff','stroke-width':2.5,'paint-order':'stroke'});
    }
    const mid=y(b.mean);
    if(o.meanMarker!==false){
      const d=Math.min(3.3,.24*w);
      hint(el('path',{class:'box-mean',d:'M'+(cx-d)+' '+(mid-d)+'l'+2*d+' '+2*d+'m0 '+(-2*d)+'l'+(-2*d)+' '+2*d,
        stroke:'#3a3035','stroke-width':1.6,fill:'none'}),b.name+' · Mean '+fmt(b.mean));
    }
    if(o.meanLine)(means[b.series]??=[]).push([cx,mid]);
    const points=(group,outlier)=>group.forEach((v,k)=>{
      const jitter=outlier?0:((k*137%233)/233-.5)*w*.64;
      hint(el('circle',{class:outlier?'box-outlier':'box-inside',cx:cx+jitter,cy:y(v),r:Math.min(outlier?2.7:2,band/5),
        fill,opacity:outlier?1:.6}),b.name+(outlier?' · Outlier ':' · ')+v);
    });
    if(o.inner)points(b.inner,false);
    if(o.outliers!==false)points(b.outliers,true);
  }
  if(o.meanLine)for(const run of (p.category?means:[means.flat()]))if(run?.length>1)
    el('polyline',{class:'mean-line',points:run.map(pair=>pair.join(',')).join(' '),stroke:'#584d52',
      'stroke-width':1.25,'stroke-dasharray':'4 3',fill:'none'});
}
