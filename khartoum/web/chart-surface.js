"use strict";
function surfaceBands(data){
  const values=data.series.flatMap(s=>s.data).filter(Number.isFinite);
  let scale=chartScale(values,true);
  if(values.length){
    const min=Math.min(...values),max=Math.max(...values),goal=(max-min)/6;
    const base=10**Math.floor(Math.log10(goal));
    const step=([1,1.5,2,2.5,3,4,5,6,8,10].find(v=>v*base>=goal)||10)*base;
    const low=Math.floor(min/step)*step,high=Math.ceil(max/step)*step;
    if(high>low&&Number.isFinite(high-low))scale={low,high,step,ticks:Math.max(1,Math.round((high-low)/step))};
  }
  const {low,step,ticks}=scale;
  const accent=data.colors[0];
  const colors=seq(ticks).map(i=>chartShade(accent,.85-1.18*(i+.5)/ticks));
  return {...scale,colors,edges:seq(ticks+1).map(i=>low+step*i)};
}
// Intersect a triangle with each value interval in the source grid. The
// same intersections form contour lines in plan view and bands in 3-D.
function surfaceIntersect(a,b,cut){
  const t=(cut-a[1])/(b[1]-a[1]);
  return [a[0]+(b[0]-a[0])*t,cut,a[2]+(b[2]-a[2])*t];
}
function clipSurface(points,cut,lower){
  const inside=p=>lower?p[1]>=cut:p[1]<=cut;
  const clipped=[];
  let prev=points.at(-1);
  for(const v of points){
    if(inside(prev)!==inside(v))clipped.push(surfaceIntersect(prev,v,cut));
    if(inside(v))clipped.push(v);
    prev=v;
  }
  return clipped;
}
function surfaceIsoline(triangle,edge){
  const points=[];
  let a=triangle.at(-1);
  for(const b of triangle){
    if((a[1]>=edge)!==(b[1]>=edge))points.push(surfaceIntersect(a,b,edge));
    a=b;
  }
  return points;
}
function drawSurface(p,data,f){
  const {series,categories}=data,n=categories.length,m=series.length;
  const {w,h,top,tick,fmt,el,hint,trim}=f;
  if(n<2||m<2){tick(w/2,h/2,'Show two or more rows and columns');return}
  const {low,high,colors,edges,ticks}=surfaceBands(data);
  const wire=wirePlot(p),flat=contourPlot(p),allPercent=series.every(s=>s.percent);
  const format=v=>allPercent?fmt(v*100)+'%':fmt(v);
  const left=(flat?75:48)+(p.yTitle?16:0),right=w-(flat?22:54);
  const roof=top+7+(p.legend?19:0),bottom=h-28-(p.xTitle?16:0);
  const {project,nearZ,side,above}=chartCamera(p,left,roof,right-left,bottom-roof);
  const place=([x,v,z])=>flat?[left+x*(right-left),bottom-z*(bottom-roof),0]:project(x,(v-low)/(high-low),z);
  const wireline=(points,color,width,attrs={})=>el('path',{d:pathPoints(points.map(place),false),fill:'none',stroke:color,'stroke-width':width,...attrs});
  const base=above?low:high;
  if(p.legend){
    const at=(w-40)/ticks;
    for(const [i,color] of colors.entries()){
      const y=top+3;
      const key=el('rect',{x:20+at*i,y:y-5,width:at,height:5,fill:color});
      hint(key,format(edges[i])+' – '+format(edges[i+1]));
    }
    const stride=Math.max(1,Math.ceil(42/at));
    for(let i=0;i<=ticks;i+=stride)tick(20+at*i,top+14,format(edges[i]),i===0?'start':i===ticks?'end':'middle',{'font-size':10});
  }
  if(!flat){
    for(const val of edges){
      const path=[[side,val,nearZ],[side,val,1-nearZ],[1-side,val,1-nearZ]];
      wireline(path,'#e0dfe0',.8);
      const [x,y]=place(path[0]);tick(x-6,y+3,format(val),'end',{'font-size':10});
    }
  }
  const count=Math.max(1,Math.ceil(n*46/(right-left)));
  for(let i=0;i<n;i+=count){
    const [x,y]=place([i/(n-1),base,flat?0:nearZ]);
    const label=trim(categories[i],Math.max(4,Math.min(13,Math.floor(count*(right-left)/n/7))));
    hint(tick(x,y+(above?17:-5),label,'middle',{class:'category'}),categories[i]);
  }
  const step=Math.max(1,Math.ceil(m*(flat?14:32)/Math.max(1,bottom-roof)));
  let prev=-Infinity;
  for(let j=0;j<m;j+=step){
    const [x,y]=place([flat?0:1-side,base,j/(m-1)]);
    if(Math.abs(prev-y)<12)continue;
    prev=y;hint(tick(x+(flat?-7:6),y+3,trim(series[j].name,flat?10:7),flat?'end':'start',{'font-size':10}),series[j].name);
  }
  drawViewTitles(p,f,left,right,roof,bottom);
  const cells=[];
  const value=(i,k)=>[i/(n-1),series[k].data[i],k/(m-1)];
  for(let k=1;k<m;k++)for(let i=1;i<n;i++){
    const points=[value(i-1,k-1),value(i,k-1),value(i,k),value(i-1,k)];
    if(points.some(row=>!Number.isFinite(row[1])))continue;
    const center=[(i-.5)/(n-1),points.reduce((sum,p)=>sum+p[1]/4,0),(k-.5)/(m-1)];
    const order=place([center[0],base,center[2]])[2];
    cells.push({points,order,center,i,k});
  }
  if(!cells.length){tick(w/2,h/2,'No complete numeric squares to plot');return}
  cells.sort((a,b)=>b.order-a.order);
  for(const {points,center,i,k} of cells){
    const group=el('g',{class:'surface-cell'});
    const title=[series[k-1],series[k]].map(s=>s.name+' · '+categories[i-1]+' '+format(s.data[i-1])+', '+categories[i]+' '+format(s.data[i])).join(' / ');
    hint(group,title);
    const paths=colors.map(()=>[]);
    for(let j=0;j<4;j++){
      const triangle=[points[j],points[(j+1)%4],center];
      const vs=triangle.map(p=>p[1]),min=Math.min(...vs),max=Math.max(...vs);
      for(let b=0;b<ticks;b++){
        if(edges[b]>max||edges[b+1]<=min&&b<ticks-1)continue;
        if(flat&&wire){
          const line=surfaceIsoline(triangle,edges[b]);
          if(line.length===2)paths[b].push(pathPoints(line.map(place),false));
        }else if(!wire){
          const area=clipSurface(clipSurface(triangle,edges[b],true),edges[b+1],false);
          if(area.length>=3)paths[b].push(pathPoints(area.map(place)));
        }
      }
    }
    for(const [b,pieces] of paths.entries())if(pieces.length){
      const color=colors[b];
      el('path',{class:wire?'isoline':'color-band',d:pieces.join(''),fill:wire?'none':color,
        stroke:wire?chartShade(color,-.14):color,'stroke-width':wire?1.7:.65,'stroke-linejoin':'round'},null,group);
    }
    const mesh=wire&&!flat;
    if(!flat||wire)el('path',{d:pathPoints(points.map(place)),class:'surface-grid',fill:'none',
      stroke:mesh?colors[Math.min(ticks-1,Math.max(0,edges.findLastIndex(edge=>edge<=center[1])))]:flat?'#85717a':'#fff',
      'stroke-opacity':mesh?1:flat?.14:.42,'stroke-width':mesh?1.4:.6},null,group);
  }
}
