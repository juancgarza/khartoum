"use strict";
function roundOptions(original){
  const hole=textInput('Hole size',original.hole??65,'number');
  const angle=textInput('First slice angle',original.angle??0,'number');
  const size=labelled('Hole size (%)',[hole]),spin=labelled('First slice (degrees)',[angle]);
  const panel=group(size,spin);
  panel.classList.add('chart-round');
  return {panel,read(p){
    delete p.angle;delete p.hole;
    size.hidden=p.kind!=='doughnut';
    spin.hidden=p.kind!=='pie'&&p.kind!=='doughnut';
    panel.hidden=size.hidden&&spin.hidden;
    if(panel.hidden)return;
    if(!size.hidden&&+hole.value!==65)p.hole=+hole.value;
    if(+angle.value!==0)p.angle=+angle.value;
  }};
}
function drawCircularChart(p,data,frame){
  const {w,h,top,el,tick,trim,fmt,hint}=frame;
  const {categories:cats,series,colors}=data;
  const n=cats.length,multi=series.length>1;
  const rings=series.map(g=>{
    const nums=g.data.map(v=>Math.max(0,v??0)),total=nums.reduce((a,b)=>a+b,0);
    return {name:g.name,nums,total};
  });
  const first=rings.find(r=>r.total>0);
  if(!first){tick(w/2,h/2,'No positive values to plot');return}
  const legend=p.legend&&w>=345,cx=legend?w*.29:w/2,cy=(top+h-12)/2;
  const radius=Math.min((h-top-16)/2,(legend?.25:.45)*w);
  const inside=p.kind==='doughnut'?radius*(p.hole??65)/100:0;
  const band=(radius-inside)/rings.length;
  for(const [k,{nums,total,name}] of rings.entries()){
    if(!total)continue;
    const mid=inside+band*(k+.5);
    let start=(p.angle||0)/360;
    nums.forEach((v,i)=>{
      if(!v)return;
      const fraction=v/total,pct=(fraction*100).toFixed(1).replace(/\.0$/,'')+'%';
      const color=colors[i%colors.length],angle=(start+fraction/2)*Math.PI*2;
      const node=el('circle',{class:'chart-slice','data-series':k,cx,cy,r:mid,
        'stroke-width':Math.max(.2,band-(multi?Math.min(1,band*.1):0)),fill:'none',stroke:color,
        transform:'rotate(-90 '+cx+' '+cy+')',pathLength:100,
        'stroke-dasharray':Math.max(.01,fraction*100-(n===1?0:.3))+' 100','stroke-dashoffset':-start*100});
      hint(node,(multi?name+' · ':'')+(cats[i]||'Item '+(i+1))+' · '+v.toLocaleString('en-US')+' ('+pct+')');
      if(p.labels&&fraction*mid*2*Math.PI>30&&band>=14){
        const a=inside?mid:radius*.66;
        tick(cx+Math.sin(angle)*a,cy-Math.cos(angle)*a+3,pct,'middle',{fill:'white','font-weight':650,'font-size':10});
      }
      start+=fraction;
    });
  }
  if(inside>22&&!multi){
    const total=fmt(first.total);
    tick(cx,cy+5,total,'middle',{fill:'#241c1f','font-size':Math.min(16,inside*2.4/total.length),'font-weight':650});
  }
  if(legend){
    const items=Math.min(n,Math.floor((h-top-8)/20)),y0=(top+h-items*20)/2+11,x=w*.57;
    for(let i=0;i<items;i++){
      const y=y0+20*i;
      if(i===items-1&&items<n){tick(x,y,'+'+(n-i)+' more','start');break}
      el('rect',{x,y:y-9,width:10,height:10,fill:colors[i%colors.length],rx:2});
      const name=cats[i]||'Item '+(i+1);
      hint(tick(x+16,y,trim(name,Math.floor((w-x-(multi?36:76))/6.5)),'start'),name);
      if(!multi)tick(w-17,y,Math.round(first.nums[i]/first.total*100)+'%','end',{'font-weight':600});
    }
  }
}
