"use strict";
const plotKinds=[
  ['column','Column'],['bar','Bar'],['line','Line'],['area','Area'],
  ['stack','Stacked column'],['scatter','Scatter'],['pie','Pie'],['doughnut','Doughnut']
];
const palettes={
  Blood:['#da1937','#a4959b','#e58649','#8b60c7','#8a3544','#c88a99','#5a668c','#66626a'],
  Stable:['#128565','#d89339','#537fb9','#9159a6','#49a7a9','#d76a61','#526a64','#7dac53'],
  Marine:['#175889','#22a09d','#90cde2','#5957ae','#2d7dbd','#7fb98e','#c5a34a','#7a83aa'],
  Orchard:['#a33456','#e57742','#e0ab42','#5c9879','#5c587f','#b07787','#935348','#8d8116'],
  Graphite:['#263c47','#567079','#8b9da6','#c1cdcf','#465366','#9d8379','#878579','#bfae9e']
};
const defaultPlot={width:580,height:308,title:'',legend:true,labels:false,byRow:false,header:true,category:true,palette:'Blood',kind:'column'};
const isRoundPlot=kind=>kind==='pie'||kind==='doughnut';
function chartShape(p){
  const across=p.r-p.l+1,down=p.d-p.t+1;
  return {points:(p.byRow?across:down)-Number(p.header),series:(p.fields?.length??(p.byRow?down:across))-Number(p.category)};
}
function validChartShape(p){
  const {points,series}=chartShape(p);
  return points>0&&series>0&&points<=4096&&series<=16&&points*series<=16384&&(!isRoundPlot(p.kind)||points<=100);
}
function validatePlot(p){
  if(!p||!plotKinds.some(([k])=>k===p.kind)||!Object.hasOwn(palettes,p.palette)||
    !['byRow','category','header','legend','labels'].every(k=>typeof p[k]==='boolean')||
    typeof p.title!=='string'||p.title.length>250||
    !['x','y','width','height','l','r','t','d'].every(k=>Number.isInteger(p[k])&&p[k]>=0)||
    p.width<280||p.width>2400||p.height<200||p.height>1600||
    p.x>=maxCols||p.y>=maxRows||p.l>p.r||p.t>p.d||p.r>=maxCols||p.d>=maxRows)
    throw Error('Invalid chart range or dimensions.');
  if(p.fields&&(!Array.isArray(p.fields)||p.fields.some(i=>!Number.isInteger(i)||i<0||i>(p.byRow?p.d-p.t:p.r-p.l))||new Set(p.fields).size!==p.fields.length))throw Error('Invalid chart series.');
  if(!validChartShape(p))throw Error(isRoundPlot(p.kind)?'Select a value series with 1–100 categories.':'Select 1–16 series, each with 1–4,096 data points and up to 16,384 values in total.');
}
function validateCharts(s){
  if(s.plot){
    const p=s.plot;
    (s.plots??=[]).push({...defaultPlot,x:p.l,y:p.d+1,...p});
    delete s.plot;
  }
  if((s.plots?.length||0)>64)throw Error('A worksheet can contain up to 64 charts.');
  for(const p of s.plots||[])validatePlot(p);
}
function plotRange(p){return [p.l,p.t,p.r,p.d]}
function plotSources(p){
  const {series,points}=chartShape(p),first=Number(p.header),label=Number(p.category);
  const at=(i,j)=>{
    const field=p.fields?.[j]??j;
    return p.byRow?[p.l+i,p.t+field]:[p.l+field,p.t+i];
  };
  const vector=j=>[...at(first,j),...at(first+points-1,j)];
  const groups=seq(isRoundPlot(p.kind)?1:series).map(k=>({
    header:p.header?at(0,k+label):null,range:vector(k+label)
  }));
  return {category:p.category?vector(0):null,groups,points,at:(i,j)=>at(i+first,j)};
}
function plotData(s,p,all=false,hidden=null){
  const idx=book.sheets.indexOf(s),src=plotSources(p),colors=palettes[p.palette];
  const read=(x,y)=>idx===book.index?valueAt(x,y):model.getFormattedCellValue(idx,y+1,x+1);
  const number=(x,y)=>numberAt(x,y,read(x,y),idx);
  const title=(g,k)=>g.header&&read(...g.header)||(p.byRow?'Row '+(g.range[1]+1):'Column '+col(g.range[0]));
  const series=src.groups.map((g,k)=>({...g,name:title(g,k),color:colors[k%colors.length],data:[]}));
  const categories=[],xData=[],indices=[];
  const visible=!all&&idx===book.index?gridState.y:null;
  for(let i=0;i<src.points;i++){
    const pos=src.at(i,0);
    if(!p.byRow&&(hidden?hidden(pos[1]):visible?.hidden(pos[1])))continue;
    if(!all&&p.byRow&&s.hiddenCols?.includes(pos[0]))continue;
    const text=p.category?read(...pos):String(i+1);
    const x=p.kind==='scatter'&&p.category?number(...pos):i+1;
    if(!all&&p.kind==='scatter'&&x==null)continue;
    categories.push(text);xData.push(x);indices.push(i);
    for(const [k,g] of series.entries())g.data.push(number(...src.at(i,k+Number(p.category))));
  }
  return {series,categories,xData,indices,colors,...src};
}
function proposeChart(range=rect(),kind='column'){
  let [l,t,r,d]=range;
  if(l===r&&t===d){
    const end=usedBounds();l=0;t=0;r=Math.min(end.x,8);d=Math.min(end.y,256);
  }
  const byRow=(t===d&&r>l)||(r-l>15&&d-t<=15);
  const category=byRow?d>t:r>l;
  const headX=l+Number(category&&!byRow),headY=t+Number(category&&byRow);
  const header=(byRow?r>l:d>t)&&numberAt(headX,headY)===null;
  const p={...defaultPlot,l,t,r,d,kind,byRow,header,category,x:l,y:d+1};
  const g=gridState;
  if(p.y>maxRows-14||d-t>=24){
    p.y=Math.max(0,Math.min(maxRows-14,firstVisibleIndex(g.y)+1));
    p.x=Math.min(maxCols-6,Math.max(firstVisibleIndex(g.x),l));
  }
  p.x=Math.min(p.x,maxCols-6);
  p.width=Math.max(300,Math.min(p.width,g.w-g.left-24));
  if(current().charts&&p.x<=7&&p.y>=4&&p.y<22)p.y=22;
  for(const other of current().plots||[]){
    if(Math.abs(p.x-other.x)<4&&Math.abs(p.y-other.y)<10)p.y=Math.min(maxRows-14,other.y+Math.ceil(other.height/g.y.normal)+1);
  }
  return p;
}
function savePlot(p,index=-1){
  validatePlot(p);
  const s=current();
  change(()=>{
    s.plots??=[];
    if(index<0)s.plots.push(p);else s.plots[index]=p;
    validateCharts(s);s.hidePlots=false;
  },true);
  focusPlot(index<0?s.plots.length-1:index);
}
function focusPlot(index){
  const p=current().plots[index],g=gridState;
  if(!p)return;
  view.scrollLeft=Math.round(Math.max(0,(g.x.start(p.x)-g.x.leading-Math.max(4,(g.w-g.x.leading-p.width)/2))/g.x.ratio)*g.scale);
  view.scrollTop=Math.round(Math.max(0,(g.y.start(p.y)-g.y.leading-Math.max(4,(g.h-g.y.leading-p.height)/2))/g.y.ratio)*g.scale);
  showWindow();$('charts').querySelector('[data-plot="'+index+'"]')?.focus({preventScroll:true});
}
function addChart(kind){savePlot(proposeChart(rect(),kind))}
function removePlot(index){change(()=>current().plots.splice(index,1),true)}
function movePlot(index,patch){
  const p={...current().plots[index],...patch};validatePlot(p);
  change(()=>current().plots[index]=p,true);
  $('charts').querySelector('[data-plot="'+index+'"]')?.focus({preventScroll:true});
}
function manageCharts(){
  const ui=panel('Charts on '+current().name,'');
  for(const [i,p] of current().plots.entries()){
    const jump=action(p.title||plotKinds.find(([id])=>id===p.kind)[1]+' · '+selectionAddress(plotRange(p)),()=>{
      ui.dialog.close();
      if(current().hidePlots)change(()=>current().hidePlots=false,true);
      focusPlot(i);
    },'grow');
    ui.content.append(group(jump,action('Edit',()=>{ui.dialog.close();chartDialog(i)},'outline')));
  }
  ui.open();
}
function chartDialog(index=-1){
  const edit=index>=0,original=edit?current().plots[index]:proposeChart();
  const ui=panel(edit?'Edit chart':'Insert chart',edit?'Save chart':'Insert chart',()=>savePlot(read(),index));
  ui.dialog.classList.add('chart-dialog');
  const type=selectInput('Chart type',plotKinds,original.kind),
    source=textInput('Data range',selectionAddress(plotRange(original))),
    title=textInput('Chart title',original.title),
    colors=selectInput('Color palette',Object.keys(palettes),original.palette),
    byRow=checkBox('Switch rows and columns',original.byRow),
    header=checkBox('Use headers',original.header),
    category=checkBox('Use category labels',original.category),
    legend=checkBox('Legend',original.legend),labels=checkBox('Data labels',original.labels);
  const preview=element('div','plot-preview'),hint=element('p');
  title.maxLength=250;
  function read(){
    const [l,t,r,d]=rangeOf(source.value);
    const p={...original,l,t,r,d,title:title.value.trim(),palette:colors.value,kind:type.value,
      header:header.el.checked,category:category.el.checked,byRow:byRow.el.checked,legend:legend.el.checked,labels:labels.el.checked};
    if(p.byRow!==original.byRow||p.category!==original.category||source.value!==selectionAddress(plotRange(original)))delete p.fields;
    if(!edit&&source.value!==selectionAddress(plotRange(original))){
      const next=proposeChart([l,t,r,d],type.value);
      p.x=next.x;p.y=next.y;
    }
    validatePlot(p);return p;
  }
  function update(){
    preview.replaceChildren();ui.message.textContent='';
    try{
      const p=read(),data=plotData(current(),p);
      const count=data.series.reduce((sum,s)=>sum+s.data.filter(Number.isFinite).length,0);
      preview.append(plotSVG(p,data,480,220));
      const side=p.byRow?'row':'column';
      hint.textContent=!count?'No numeric points in this selection.':isRoundPlot(p.kind)?'Shows positive values from the first data '+side+'.':
        data.series.length+' series · '+data.categories.length+' points each · one series per '+side+'.';
    }catch(err){ui.message.textContent=err.message;hint.textContent=''}
  }
  ui.content.append(group(labelled('Chart type',[type]),labelled('Data range',[source])),
    group(labelled('Title',[title]),labelled('Palette',[colors])),
    group(byRow.row,header.row,category.row),group(legend.row,labels.row),preview,hint);
  if(original.fields)ui.content.append(element('p','','This chart uses selected '+(original.byRow?'rows':'columns')+'. Changing the range or orientation includes every series in the new range.'));
  if(edit)ui.footer.prepend(action('Remove',()=>{ui.dialog.close();removePlot(index)},'danger','Trash2'));
  ui.content.addEventListener('input',update);
  ui.open(source);update();
}

function plotSVG(p,data,width=p.width,height=p.height){
  const ns='http://www.w3.org/2000/svg',svg=document.createElementNS(ns,'svg');
  const w=width,h=height,round=isRoundPlot(p.kind);
  const {categories:cats,series,colors,xData}=data;
  const n=cats.length,compact=new Intl.NumberFormat('en-US',{notation:'compact',maximumFractionDigits:2});
  const fmt=x=>Math.abs(x)<1e-12?'0':Math.abs(x)<.001?x.toExponential(1):compact.format(x);
  const trim=(s,max)=>s.length>max?s.slice(0,Math.max(1,max-1))+'…':s;
  const title=p.title||series.length===1&&series[0].name||'';
  const el=(tag,attr={},text,parent=svg)=>{
    const node=document.createElementNS(ns,tag);
    for(const [k,v] of Object.entries(attr))if(v!=null)node.setAttribute(k,String(v));
    if(text!=null)node.textContent=String(text);
    parent.append(node);return node;
  };
  const tick=(x,y,text,anchor='middle',attrs={})=>el('text',{x,y,'text-anchor':anchor,...attrs},text);
  const hint=(node,label)=>el('title',{},label,node);
  const line=(x1,y1,x2,y2,zero=false)=>el('line',{x1,x2,y1,y2,stroke:zero?'#a8bdb5':'#dde7e3','stroke-dasharray':zero?'':'3 3'});
  svg.setAttribute('viewBox','0 0 '+w+' '+h);svg.setAttribute('width',w);svg.setAttribute('height',h);
  svg.setAttribute('font-family','system-ui, Arial, sans-serif');svg.setAttribute('font-size','11');
  svg.setAttribute('fill','#60595c');svg.setAttribute('role','img');
  svg.setAttribute('aria-label',(title||plotKinds.find(([k])=>k===p.kind)[1])+' chart of '+selectionAddress(plotRange(p)));
  svg.classList.add('plot-svg');el('rect',{width:w,height:h,fill:'#fff',rx:8});
  if(title)tick(18,26,trim(title,Math.floor((w-108)/8)),'start',{fill:'#211d1f','font-weight':650,'font-size':15});
  let top=title?43:25;
  if(!round&&p.legend&&(series.length>1||p.title)){
    let x=18;
    for(const item of series){
      const label=trim(item.name,22),len=label.length*6.6+29;
      if(x+len>w-15){x=18;top+=17}
      if(top>h*.37){tick(x,top+4,'…','start');break}
      el('rect',{x,y:top-5,width:10,height:10,rx:2,fill:item.color});
      hint(tick(x+15,top+4,label,'start'),item.name);
      x+=len;
    }
    top+=16;
  }
  const empty=()=>tick(w/2,h/2,'No numeric data to plot');
  if(!n||!series.some(s=>s.data.some(Number.isFinite))){empty();return svg}
  if(round){
    const nums=series[0].data.map(v=>Math.max(0,v??0)),total=nums.reduce((a,b)=>a+b,0);
    if(!total){empty();return svg}
    const legend=p.legend&&w>=345,cx=legend?w*.29:w/2,cy=(top+h-12)/2,
      radius=Math.min((h-top-16)/2,(legend?.25:.45)*w),
      inside=p.kind==='pie'?0:radius*.65;
    let start=0;
    nums.forEach((v,i)=>{
      if(!v)return;
      const fraction=v/total,pct=(fraction*100).toFixed(1).replace(/\.0$/,'')+'%';
      const color=colors[i%colors.length],angle=(start+fraction/2)*Math.PI*2;
      const node=el('circle',{cx,cy,r:(radius+inside)/2,'stroke-width':radius-inside,fill:'none',stroke:color,
        transform:'rotate(-90 '+cx+' '+cy+')',pathLength:100,'stroke-dasharray':Math.max(.01,fraction*100-(n===1?0:.3))+' 100','stroke-dashoffset':-start*100});
      hint(node,(cats[i]||'Item '+(i+1))+' · '+v.toLocaleString('en-US')+' ('+pct+')');
      if(p.labels&&fraction>=.09&&radius>70){
        const a=(inside+radius)*.5;
        tick(cx+Math.sin(angle)*a,cy-Math.cos(angle)*a+3,pct,'middle',{fill:'white','font-weight':650,'font-size':10});
      }
      start+=fraction;
    });
    if(inside)tick(cx,cy+5,fmt(total),'middle',{fill:'#241c1f','font-size':16,'font-weight':650});
    if(legend){
      const items=Math.min(n,Math.floor((h-top-8)/20)),y0=(top+h-items*20)/2+11,x=w*.57;
      for(let i=0;i<items;i++){
        const y=y0+20*i;
        if(i===items-1&&items<n){tick(x,y,'+'+(n-i)+' more','start');break}
        el('rect',{x,y:y-9,width:10,height:10,fill:colors[i%colors.length],rx:2});
        const name=cats[i]||'Item '+(i+1);
        hint(tick(x+16,y,trim(name,Math.floor((w-x-76)/6.5)),'start'),name);
        tick(w-17,y,Math.round(nums[i]/total*100)+'%','end',{'font-weight':600});
      }
    }
    return svg;
  }
  const bars=p.kind==='bar',scatter=p.kind==='scatter',stack=p.kind==='stack';
  const left=bars?Math.min(135,Math.max(55,w*.22)):60,right=w-22,bottom=h-32;
  top+=p.labels?12:5;
  const vals=series.flatMap(s=>s.data).filter(Number.isFinite);
  let low=Math.min(0,...vals),high=Math.max(0,...vals);
  if(stack){
    const sums=seq(n).map(i=>series.reduce(([neg,pos],s)=>{
      const v=s.data[i]||0;return v<0?[neg+v,pos]:[neg,pos+v];
    },[0,0]));
    low=Math.min(...sums.map(s=>s[0]));high=Math.max(...sums.map(s=>s[1]));
  }
  if(low===high)high=low+1;
  const target=(high-low)/4,base=10**Math.floor(Math.log10(target));
  const step=([1,2,2.5,5,10].find(v=>v*base>=target)||10)*base;
  low=Math.floor(low/step)*step;high=Math.ceil(high/step)*step;
  const screen=v=>bars?left+(right-left)*(v-low)/(high-low):bottom-(bottom-top)*(v-low)/(high-low);
  const slots=(bars?bottom-top:right-left)/n;
  const at=i=>(bars?top:left)+(i+.5)*slots;
  const first=Math.min(...xData),last=Math.max(...xData);
  const xPos=i=>scatter?(first===last?(left+right)/2:left+(xData[i]-first)/(last-first)*(right-left)):at(i);
  for(let j=0;j<=Math.round((high-low)/step);j++){
    const v=low+j*step,z=screen(v);
    if(bars){line(z,top,z,bottom,v===0);tick(z,bottom+19,fmt(v))}
    else {line(left,z,right,z,v===0);tick(left-9,z+3,fmt(v),'end')}
  }
  if(scatter){
    const slots=first===last?0:Math.min(6,Math.floor((right-left)/55));
    for(let i=0;i<=slots;i++){
      const ratio=slots?i/slots:.5;
      tick(left+ratio*(right-left),bottom+19,fmt(first+ratio*(last-first)));
    }
  }else{
    const stride=Math.max(1,Math.ceil((bars?18:62)/slots));
    for(let i=0;i<n;i+=stride){
      const label=trim(cats[i],bars?Math.floor((left-16)/6.8):Math.min(18,Math.max(5,Math.floor(slots*stride/7))));
      const t=bars?tick(left-8,at(i)+3,label,'end'):tick(at(i),bottom+19,label);
      t.setAttribute('class','category');hint(t,cats[i]);
    }
  }
  const positive=seq(n).map(()=>0),negative=positive.slice();
  series.forEach(({data:points,name,color},k)=>{
    if(p.kind==='line'||p.kind==='area'){
      let segment=[];
      const draw=()=>{
        if(!segment.length)return;
        const coords=segment.map(i=>xPos(i)+','+screen(points[i])).join(' ');
        if(p.kind==='area')el('polygon',{points:xPos(segment[0])+','+screen(0)+' '+coords+' '+xPos(segment.at(-1))+','+screen(0),fill:color,'fill-opacity':.17});
        el('polyline',{points:coords,stroke:color,fill:'none','stroke-width':2.25,'stroke-linejoin':'round'});
        segment=[];
      };
      points.forEach((v,i)=>{if(v===null)draw();else segment.push(i)});
      draw();
    }
    points.forEach((v,i)=>{
      if(v==null)return;
      const x=xPos(i);let mark,lx=x,ly=screen(v)+(v<0?14:-7);
      if(scatter||p.kind==='line'||p.kind==='area'){
        if(n>600&&!scatter)return;
        mark=el('circle',{cx:x,cy:screen(v),r:n>300?1.7:3.6,fill:color,stroke:'white','stroke-width':.8,'fill-opacity':scatter?.8:1});
      }else{
        const group=stack?1:series.length,size=slots*.76/group,
          center=at(i)-slots*.38+size*((stack?0:k)+.5);
        const sums=v<0?negative:positive,start=stack?sums[i]:0;
        sums[i]+=v;
        const sizeVal=Math.abs(screen(start+v)-screen(start)),origin=Math.min(screen(start),screen(start+v));
        if(bars){lx=screen(v)+(v<0?-5:5);ly=center+3}
        else{lx=center;if(stack)ly=origin+sizeVal/2+3}
        mark=el('rect',{x:bars?origin:center-size*.46,y:bars?center-size*.46:origin,
          width:bars?sizeVal:Math.max(.2,size*.92),height:bars?Math.max(.2,size*.92):sizeVal,fill:color,rx:stack?0:Math.min(3,size*.15)});
      }
      hint(mark,name+' · '+cats[i]+' · '+v.toLocaleString('en-US',{maximumFractionDigits:9}));
      if(p.labels&&n*series.length<=36){
        tick(lx,ly,fmt(v),bars?v<0?'end':'start':'middle',{'font-size':10,fill:stack?'white':'#324c42'});
      }
    });
  });
  return svg;
}

function exportChart(p,png=false){
  const svg=plotSVG(p,plotData(current(),p)),xml=new XMLSerializer().serializeToString(svg),
    filename=(p.title||current().name+' '+p.kind).replace(/[\\/:*?"<>|]/g,'-');
  if(!png){download(filename+'.svg',xml,'image/svg+xml');return}
  const img=new Image(),src=URL.createObjectURL(new Blob([xml],{type:'image/svg+xml'}));
  img.onload=()=>{
    URL.revokeObjectURL(src);
    const canvas=element('canvas');
    canvas.width=2*p.width;canvas.height=2*p.height;
    canvas.getContext('2d').drawImage(img,0,0,canvas.width,canvas.height);
    canvas.toBlob(blob=>{if(blob)download(filename+'.png',blob,'image/png')});
  };
  img.onerror=()=>{URL.revokeObjectURL(src);notice('Unable to render this chart.')};
  img.src=src;
}
function chartMenu(el,index){
  const p=current().plots[index];
  popup(el,[
    ['Edit chart…',()=>chartDialog(index),'Settings2'],
    ['Go to data',()=>goTo(selectionAddress(plotRange(p))),'Table'],
    ['Duplicate chart',()=>savePlot({...p,x:Math.min(maxCols-6,p.x+1),y:Math.min(maxRows-14,p.y+2)}),'Copy'],
    ['Download PNG',()=>exportChart(p,true),'ImageDown'],
    ['Download SVG',()=>exportChart(p),'Download'],
    ['Remove chart',()=>removePlot(index),'Trash2']
  ]);
}
function chartDrag(e,frame,index,resize){
  if(e.button!==0||e.target.closest('button'))return;
  e.preventDefault();e.stopPropagation();
  const left=frame.offsetLeft,top=frame.offsetTop,g=gridState,p=current().plots[index],
    x0=e.clientX,y0=e.clientY,origin=e.currentTarget,id=e.pointerId;
  frame.focus({preventScroll:true});origin.setPointerCapture(id);
  const clamp=(n,low,high)=>Math.min(high,Math.max(low,n));
  let change=null;
  origin.onpointermove=event=>{
    const dx=Math.round((event.clientX-x0)/g.scale),dy=Math.round((event.clientY-y0)/g.scale);
    if(Math.abs(dx)+Math.abs(dy)<4&&!change)return;
    if(resize){
      const width=clamp(p.width+dx,280,2400),height=clamp(p.height+dy,200,1600);
      Object.assign(frame.style,{width:width+'px',height:height+'px'});
      change={width,height};
    }else{
      const nearest=(axis,px,limit)=>{
        const logical=Math.max(axis.heading,px+axis.scroll);
        let i=Math.min(axis.items-1,axis.indexAt(logical));
        if(logical-axis.edge(i)>axis.size(axis.coordinate(i))*.5)i++;
        return clamp(axis.coordinate(Math.min(axis.items-1,i))||0,0,limit);
      };
      const x=nearest(g.x,left+dx-4,maxCols-1),y=nearest(g.y,top+dy-4,maxRows-1);
      change={x,y};
      frame.style.left=Math.round(g.x.start(x)-g.x.scroll+4)+'px';
      frame.style.top=Math.round(g.y.start(y)-g.y.scroll+4)+'px';
    }
  };
  origin.onpointerup=origin.onpointercancel=event=>{
    origin.onpointermove=origin.onpointerup=origin.onpointercancel=null;
    origin.releasePointerCapture(id);
    if(event.type==='pointerup'&&change&&Object.keys(change).some(k=>change[k]!==p[k]))movePlot(index,change);
    else {frame.style.width=p.width+'px';frame.style.height=p.height+'px';placeCharts()}
  };
}
function renderPlot(p,index){
  const frame=element('div','custom-chart'),grip=element('div','chart-grip'),controls=element('div','chart-actions'),handle=element('div','chart-resize');
  frame.dataset.plot=String(index);frame.tabIndex=0;frame.role='group';
  frame.setAttribute('aria-label',(p.title||'Chart '+(index+1))+' · '+selectionAddress(plotRange(p)));
  Object.assign(frame.style,{width:p.width+'px',height:p.height+'px'});
  grip.title='Drag to move · double-click to edit';handle.title='Drag to resize';
  grip.onpointerdown=e=>chartDrag(e,frame,index,false);
  handle.onpointerdown=e=>chartDrag(e,frame,index,true);
  controls.append(button('Edit chart','SquarePen',()=>chartDialog(index)),button('Chart options','Ellipsis',el=>chartMenu(el,index)));
  frame.ondblclick=e=>{if(!e.target.closest('button'))chartDialog(index)};
  frame.oncontextmenu=e=>{e.preventDefault();chartMenu(controls,index)};
  frame.onpointerdown=e=>{if(!e.target.closest('button'))frame.focus({preventScroll:true})};
  frame.onkeydown=e=>{
    if(e.target!==frame||e.ctrlKey||e.metaKey)return;
    if(!['ArrowUp','ArrowLeft','ArrowDown','ArrowRight','Enter','Escape','Delete','Backspace'].includes(e.key))return;
    e.preventDefault();e.stopPropagation();
    if(e.key==='Enter'){chartDialog(index);return}
    if(e.key==='Escape'){focusGrid();return}
    if(e.key==='Delete'||e.key==='Backspace'){removePlot(index);focusGrid();return}
    const dx=e.key==='ArrowLeft'?-1:e.key==='ArrowRight'?1:0,dy=e.key==='ArrowUp'?-1:e.key==='ArrowDown'?1:0;
    const patch=e.shiftKey?{width:Math.min(2400,Math.max(280,p.width+dx*20)),height:Math.min(1600,Math.max(200,p.height+dy*20))}:
      {x:Math.min(maxCols-1,Math.max(0,p.x+dx)),y:Math.min(maxRows-1,Math.max(0,p.y+dy))};
    movePlot(index,patch);
  };
  frame.append(plotSVG(p,plotData(current(),p)),grip,controls,handle);
  return frame;
}
function drawCharts(){
  const charts=$('charts'),s=current();charts.replaceChildren();
  if(s.charts&&!activeFilters().length){
    const pair=element('div','budget-charts');
    charts.append(pair);drawBudget(pair);
  }
  if(!s.hidePlots)for(const [index,p] of (s.plots||[]).entries()){
    charts.append(renderPlot(p,index));
  }
}
function placeCharts(){
  const layer=$('charts'),g=gridState;
  if(!layer.childElementCount)return;
  Object.assign(layer.style,{
    width:g.w+'px',height:g.h+'px',top:view.scrollTop/g.scale+'px',left:view.scrollLeft/g.scale+'px',
    clipPath:'inset('+g.top+'px 0 0 '+g.left+'px)'
  });
  for(const el of layer.children){
    const p=current().plots?.[el.dataset.plot];
    const left=g.x.start(p?p.x:0)-g.x.scroll+(p?4:8);
    const top=g.y.start(p?p.y:13)-g.y.scroll+(p?4:-12);
    el.style.left=Math.round(left)+'px';el.style.top=Math.round(top)+'px';
    const fromTop=p&&p.y<g.y.fixed?g.top:g.y.leading,fromLeft=p&&p.x<g.x.fixed?g.left:g.x.leading;
    el.style.clipPath=top<fromTop||left<fromLeft?'inset('+Math.max(0,fromTop-top)+'px 0 0 '+Math.max(0,fromLeft-left)+'px)':'';
  }
  highlightCharts();
}
function highlightCharts(){
  const g=gridState,layer=$('charts');
  if(!g.x||!layer?.childElementCount)return;
  const editingCell=document.activeElement===grid||document.activeElement===edit||document.activeElement===bar;
  const x=g.x.screen(a.x)+Math.min(14,g.x.size(a.x)/2),y=g.y.screen(a.y)+g.y.size(a.y)/2;
  for(const el of layer.children){
    const covered=x>=el.offsetLeft&&x<el.offsetLeft+el.offsetWidth&&y>=el.offsetTop&&y<el.offsetTop+el.offsetHeight;
    el.classList.toggle('cell-under',editingCell&&covered);
  }
}
