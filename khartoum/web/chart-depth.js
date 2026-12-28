"use strict";
function drawDepthPlot(p,data,f){
  if(p.kind==='pie3D')return drawDeepPie(p,data,f);
  if(surfacePlot(p))return drawSurface(p,data,f);
  const {w,h,top,tick,el,trim,hint,fmt}=f;
  const {categories:cats,series}=data,n=cats.length,m=series.length;
  const {family,stack,percent}=chartKind(p.kind);
  const bars=family==='bar',ribbon=family==='line',area=family==='area',plane=!depthKind(p.kind)[4];
  const left=(bars?80:54)+(p.yTitle?15:0),right=w-(plane?20:42);
  const floor=h-29-(p.xTitle?15:0),roof=top+8;
  const camera=chartCamera(p,left,roof,right-left,floor-roof);
  const {project,nearZ,nearX,above,side}=camera;
  const layers=stack?stackedData(series,n,percent):null;
  const scale=chartScale((layers||series).flatMap(g=>g.end||g.data));
  const {low,high,step,ticks}=scale;
  const frac=value=>Math.max(0,Math.min(1,(value-low)/(high-low)));
  const screen=(category,value,z)=>bars?project(frac(value),1-category,z):project(category,frac(value),z);
  const valueFormat=value=>percent||series.every(g=>g.percent)?fmt(value*100)+'%':fmt(value);
  const back=1-nearZ,edge=bars?1:side;
  const path=(points,color,stroke='none',width=1,parent)=>el('path',{
    d:pathPoints(points,color!=='none'),fill:color,stroke,'stroke-width':width,'stroke-linejoin':'round'
  },null,parent);
  for(let i=0;i<=ticks;i++){
    const val=low+i*step;
    const a=screen(edge,val,nearZ),b=screen(edge,val,back),c=screen(1-edge,val,back);
    path([a,b,c],'none',Math.abs(val)<1e-13?'#b5adaf':'#e6e2e3');
    if(bars)tick(a[0],a[1]+17,valueFormat(val));
    else tick(a[0]-8,a[1]+3,valueFormat(val),'end');
  }
  const base=above?low:high;
  const span=bars?floor-roof:right-left;
  const stride=Math.max(1,Math.ceil(n*(bars?18:50)/Math.max(1,span)));
  const center=i=>area||ribbon?(n===1?.5:i/(n-1)):(i+.5)/n;
  for(let i=0;i<n;i+=stride){
    const [x,y]=screen(center(i),bars?(side?high:low):base,nearZ);
    const name=trim(cats[i],bars?10:Math.max(4,Math.min(15,Math.floor(span*stride/n/7))));
    const node=bars?tick(x-8,y+3,name,'end'):tick(x,y+(above?17:-5),name);
    node.setAttribute('class','category');hint(node,cats[i]);
  }
  if(!plane&&!p.legend){
    let last=-Infinity;
    const order=seq(m);
    if(!nearZ)order.reverse();
    for(const k of order){
      const [x,y]=screen(1-side,base,(k+.5)/m);
      if(Math.abs(y-last)<12)continue;
      last=y;hint(tick(x+5,y+3,trim(series[k].name,6),'start',{'font-size':10}),series[k].name);
    }
  }
  drawViewTitles(p,f,left,right,roof,floor);
  const solids=[],labels=[];
  const pointTitle=(g,i)=>g.name+' · '+cats[i]+' · '+g.data[i].toLocaleString('en-US',{maximumFractionDigits:9});
  const quad=(a,b,c,d)=>[a,b,c,d];
  for(const [k,g] of series.entries()){
    const end=layers?.[k].end||g.data,start=layers?.[k].start;
    const centerZ=plane?.5:(k+.5)/m;
    const half=(plane?.36:.28/m)*(nearZ?-1:1);
    const front=centerZ-half,rear=centerZ+half;
    const {color}=g,shade=chartShade(color,-.25),light=chartShade(color,.23);
    for(const [i,v] of end.entries()){
      if(v==null)continue;
      const from=start?.[i]??0,caption=pointTitle(g,i);
      const count=stack||!plane?1:m,slot=stack||!plane?0:k;
      const size=.78/(n*count),x=center(i)+(slot-(count-1)/2)*size;
      const a=screen(x,v,front),b=screen(x,v,rear);
      if(p.labels&&n*m<=24){
        const text=percent?fmt(100*(v-from))+'%':g.percent?fmt(g.data[i]*100)+'%':fmt(g.data[i]);
        const [cx,cy]=stack?screen(x,(v+from)/2,front):a;
        labels.push([cx,cy,text,v-from]);
      }
      if(ribbon||area){
        if(i===0||end[i-1]==null){
          const single=i+1===n||end[i+1]==null;
          if(single)hint(el('circle',{class:'chart-ribbon',cx:a[0],cy:a[1],r:3,fill:color}),caption);
          continue;
        }
        const prev=center(i-1),u=end[i-1],u0=start?.[i-1]??0;
        const c=screen(prev,u,front),d=screen(prev,u,rear);
        const order=project((x+prev)/2,.5,centerZ)[2];
        solids.push({order,height:(u+v)/2,draw(){
          const group=el('g',{class:ribbon?'chart-ribbon':'chart-area3d'});
          hint(group,pointTitle(g,i-1)+' → '+caption);
          if(area){
            path(quad(c,a,screen(x,from,front),screen(prev,u0,front)),color,'none',0,group);
            if(i===1&&!nearX||i===n-1&&nearX){
              const near=nearX?x:prev,bottom=nearX?from:u0;
              path(quad(nearX?a:c,nearX?b:d,screen(near,bottom,rear),screen(near,bottom,front)),shade,'none',0,group);
            }
          }
          path(quad(c,d,b,a),area?light:color,area?light:color,.55,group);
          if(ribbon)path([c,a],'none',shade,1.3,group);
        }});
      }else{
        const width=size*.45;
        const l=x-width,r=x+width,visible=bars?above?l:r:nearX?r:l;
        const cap=bars?nearX?Math.max(from,v):Math.min(from,v):above?Math.max(from,v):Math.min(from,v);
        // Sort the bases independently of value, then paint each stack
        // from the obscured end towards the visible cap.
        const order=screen(x,0,centerZ)[2];
        solids.push({order,height:v,draw(){
          const group=el('g',{class:'chart-prism'});
          hint(group,caption);
          path([screen(l,from,front),screen(l,v,front),screen(r,v,front),screen(r,from,front)],color,'none',0,group);
          path([screen(visible,from,front),screen(visible,v,front),screen(visible,v,rear),screen(visible,from,rear)],bars?light:shade,'none',0,group);
          path([screen(l,cap,front),screen(r,cap,front),screen(r,cap,rear),screen(l,cap,rear)],bars?shade:light,'none',0,group);
        }});
      }
    }
  }
  solids.sort((a,b)=>b.order-a.order||((bars?nearX:above)?1:-1)*(a.height-b.height));
  for(const solid of solids)solid.draw();
  for(const [x,y,text,value] of labels)tick(x+(bars&&!stack?(value>0?6:-6):0),y+(stack||bars?3:value>=0?-5:12),
    text,bars&&!stack?value>0?'start':'end':'middle',{'font-size':10,fill:stack?'white':'#463f44'});
}
function drawViewTitles(p,{tick,w,h,trim},left,right,roof,floor){
  if(p.xTitle)tick((left+right)/2,h-7,trim(p.xTitle,Math.floor((w-40)/7)),'middle',{class:'axis-title','font-weight':600});
  if(p.yTitle){
    const y=(floor+roof)/2;
    tick(13,y,trim(p.yTitle,Math.max(6,Math.floor((floor-roof)/7))),'middle',
      {class:'axis-title','font-weight':600,transform:'rotate(-90 13 '+y+')'});
  }
}

function drawDeepPie(p,data,f){
  const {w,h,top,tick,trim,el,hint}=f;
  const {categories:cats,colors}=data,view=chartView(p);
  const nums=data.series[0].data.map(v=>Math.max(0,v??0));
  const total=nums.reduce((a,b)=>a+b,0);
  if(!total){tick(w/2,h/2,'No positive values to plot');return}
  const legend=p.legend&&w>=345,room=h-top-22;
  const ratio=Math.max(.14,Math.sin(Math.abs(view.tilt)*Math.PI/180));
  const depth=Math.max(1,Math.min(28,room*.16)*Math.sqrt(1-ratio*ratio));
  const cx=legend?w*.29:w/2,cy=top+(room-depth)/2+6;
  const rx=Math.min((room-depth)/2/ratio,(legend?.245:.42)*w),ry=rx*ratio;
  const point=(angle,drop=0)=>[cx+rx*Math.sin(angle),cy-ry*Math.cos(angle)+drop];
  const parts=[];
  let current=view.turn*Math.PI/180;
  for(const [i,v] of nums.entries()){
    if(!v)continue;
    const fraction=v/total,color=colors[i%colors.length],end=current+fraction*2*Math.PI;
    const tag=cats[i]||'Item '+(i+1),pct=(+((fraction*100).toFixed(1)))+'%';
    const title=tag+' · '+v.toLocaleString('en-US')+' ('+pct+')';
    for(let k=0;k<2;k++){
      const a=Math.max(current,(2*k+.5)*Math.PI),b=Math.min(end,(2*k+1.5)*Math.PI);
      if(b<=a)continue;
      const path='M'+point(a)+'A'+rx+','+ry+' 0 0 1 '+point(b)+'L'+point(b,depth)+'A'+rx+','+ry+' 0 0 0 '+point(a,depth)+'Z';
      hint(el('path',{class:'pie-wall',d:path,fill:chartShade(color,-.32)}),title);
    }
    const mid=(current+end)/2;
    const arc=t=>'A'+rx+','+ry+' 0 0 1 '+point(t);
    const d='M'+cx+','+cy+'L'+point(current)+arc(mid)+arc(end)+'Z';
    parts.push({i,d,color,title,mid,fraction,pct,tag});current=end;
  }
  for(const {d,color,title} of parts)
    hint(el('path',{class:'chart-slice',d,fill:color,stroke:'#fff','stroke-width':.7}),title);
  for(const [i,{mid,fraction,pct,color,tag}] of parts.entries()){
    if(p.labels&&fraction>.08&&ry>32)
      tick(cx+.66*rx*Math.sin(mid),cy-.66*ry*Math.cos(mid)+3,pct,'middle',{fill:'#fff','font-weight':650,'font-size':10});
    if(!legend)continue;
    const limit=Math.min(parts.length,Math.floor(room/19));
    if(i>=limit)continue;
    const x=w*.57,y=(top+h-limit*19)/2+8+i*19;
    if(i===limit-1&&parts.length>limit){tick(x,y,'+'+(parts.length-i)+' more','start');break}
    el('rect',{x,y:y-9,width:10,height:10,rx:2,fill:color});
    hint(tick(x+16,y,trim(tag,Math.floor((w-x-78)/6.6)),'start'),tag);
    tick(w-17,y,pct,'end',{'font-weight':600});
  }
}
