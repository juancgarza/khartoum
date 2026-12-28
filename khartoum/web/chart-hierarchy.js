"use strict";
// Excel omits repeated ancestors in many hierarchy sources. Resolve the
// parent path before filtering. A last nonblank ancestor can itself be
// a leaf, so a short branch does not grow a chain of blank descendants.
function chartPath(labels,prior){
  const last=labels.findLastIndex(v=>v!=='');
  const path=[];
  let same=true;
  for(let i=0;i<=(last<0?labels.length-1:last);i++){
    const value=labels[i]||(same&&i<labels.length-1&&prior[i])||'(Blank)';
    path.push(value);
    same&&=value===prior[i];
  }
  return path;
}
function chartTree(data){
  const node=(name,path)=>({name,path,size:0,own:0,items:new Map()});
  const root=node('',[]);
  const weights=data.series[0].data;
  for(const [j,labels] of data.paths.entries()){
    const value=weights[j];
    if(!(value>0))continue;
    let item=root;
    item.size+=value;
    for(const text of labels){
      const key=text.toUpperCase();
      if(!item.items.has(key))item.items.set(key,node(text,[...item.path,text]));
      item=item.items.get(key);item.size+=value;
    }
    item.own+=value;
  }
  if(!(root.size>0))throw RangeError('Choose positive values for a hierarchy chart.');
  if(!Number.isFinite(root.size))throw RangeError('The hierarchy total is too large.');
  const finish=item=>{
    const children=[...item.items.values()];
    if(item.own>0&&children.length)children.push({...node('(Blank)',[...item.path,'(Blank)']),size:item.own});
    item.children=children.sort((a,b)=>b.size-a.size);
    delete item.items;
    for(const child of children)finish(child);
  };
  finish(root);
  return root;
}
// Lay out descending areas in strips. End each strip when adding another
// node would increase the worst aspect ratio. Roundoff stays in the last
// cell of each strip so the tiling covers the entire parent exactly.
function treeRectangles(items,x,y,w,h){
  const total=items.reduce((n,item)=>n+item.size,0);
  const boxes=[],areas=items.map(item=>(item.size/total)*w*h);
  let first=0;
  while(first<items.length&&w>0&&h>0){
    const wide=w>=h,side=wide?h:w;
    let end=first,sum=0,score=Infinity;
    while(end<items.length){
      const next=sum+areas[end],ratio=next*next/(side*side);
      const worst=Math.max(areas[first]/ratio,ratio/areas[end]);
      if(end>first&&worst>score)break;
      end++;score=worst;sum=next;
    }
    const thickness=end===items.length?(wide?w:h):Math.min(wide?w:h,sum/side);
    if(!(thickness>0))break;
    let offset=0;
    for(let j=first;j<end;j++){
      const length=j+1===end?side-offset:Math.min(side-offset,areas[j]/thickness);
      boxes.push({item:items[j],x:wide?x:x+offset,y:wide?y+offset:y,
        w:wide?thickness:length,h:wide?length:thickness});
      offset+=length;
    }
    if(wide){x+=thickness;w-=thickness}else{y+=thickness;h-=thickness}
    first=end;
  }
  return boxes;
}
function treeTone(hex,amount){
  const rgb=hex.match(/[0-9a-f]{2}/gi).map(n=>parseInt(n,16));
  return '#'+rgb.map(n=>Math.round(n+(255-n)*amount).toString(16).padStart(2,'0')).join('');
}
function treeInk(hex){
  const [r,g,b]=hex.match(/[0-9a-f]{2}/gi).map(n=>parseInt(n,16)/255).map(n=>n<=.04045?n/12.92:((n+.055)/1.055)**2.4);
  return .2126*r+.7152*g+.0722*b>.18?'#171217':'#fff';
}
function drawChartTree(p,data,f){
  const {el,hint,tick,fmt,w,h,trim}=f,root=chartTree(data),o=p.modern||{};
  const color=(i)=>o.colors?.[i]||data.colors[i%data.colors.length];
  const name=item=>item.path.join(' / ')+' · '+item.size.toLocaleString('en-US',{maximumSignificantDigits:14})+
    ' · '+fmt(item.size/root.size*100)+'%';
  modernKey(p,root.children.map((item,i)=>[item.name,color(i)]),f);
  const top=Math.max(f.top-8,10),height=h-top-10;
  if(p.kind==='treemap'){
    const layout=o.parent||'banner';
    const paint=(item,x,y,width,height,fill,index)=>{
      const leaf=!item.children.length;
      if(width<.25||height<.25)return;
      const tint=leaf?treeTone(fill,.09*(index%4)):fill;
      const rect=el('rect',{class:leaf?'treemap-cell':'treemap-group',x,y,width,height,fill:tint,stroke:'#fff','stroke-width':1.3});
      hint(rect,name(item));
      const banner=!leaf&&layout==='banner'&&height>=36&&width>=30?18:0;
      if(!leaf&&height>banner+3&&width>3){
        treeRectangles(item.children,x+1,y+1+banner,width-2,height-2-banner).forEach((box,j)=>
          paint(box.item,box.x,box.y,box.w,box.h,treeTone(fill,.12),j));
      }
      const overlay=!leaf&&layout==='overlapping'&&height>=24;
      if(leaf&&!p.labels||!leaf&&!banner&&!overlay||height<15||width<19)return;
      const max=Math.floor((width-8)/6.35),amount=fmt(item.size);
      const showName=o.labelCategory!==false||!leaf;
      const showValue=leaf&&p.labels&&o.labelValue!==false;
      const both=showName&&showValue&&height>31&&amount.length<=max;
      const text=showName?item.name:amount;
      const style={fill:treeInk(tint),'font-weight':600,'font-size':11,'pointer-events':'none'};
      if(overlay){
        const label=trim(item.name,max);
        el('rect',{x:x+3,y:y+3,width:Math.min(width-6,label.length*6.5+10),height:17,rx:3,fill:'#221b20','fill-opacity':.82,'pointer-events':'none'});
        tick(x+7,y+15,label,'start',{...style,fill:'white','font-size':10});
        return;
      }
      tick(x+5,y+(banner?13:both?14:Math.min(16,height/2+4)),trim(text,max),'start',style);
      if(both)tick(x+5,y+27,amount,'start',{...style,'font-weight':400,'font-size':10});
    };
    treeRectangles(root.children,10,top,w-20,height).forEach((b,i)=>paint(b.item,b.x,b.y,b.w,b.h,color(i),0));
    return;
  }
  const depth=item=>item.children.length?1+Math.max(...item.children.map(depth)):0;
  const levels=depth(root),radius=Math.min(w-22,height)/2,cx=w/2,cy=top+height/2;
  const point=(r,a)=>[cx+r*Math.cos(a),cy+r*Math.sin(a)];
  const draw=(parent,start,end,level,fill)=>{
    let a=start;
    const r0=level*radius/levels,r1=(level+1)*radius/levels;
    for(const [i,item] of parent.children.entries()){
      const b=i===parent.children.length-1?end:a+(end-start)*item.size/parent.size;
      if(b-a<1e-8)continue;
      const middle=(a+b)/2;
      const tint=fill?treeTone(fill,.15+.055*(i%4)):color(i);
      // Two arcs also handle a full circle, whose endpoints coincide.
      const arc=(r,angle,sweep)=>'A'+r+','+r+' 0 0 '+sweep+' '+point(r,angle);
      const d='M'+point(r1,a)+arc(r1,middle,1)+arc(r1,b,1)+'L'+point(r0,b)+
        (r0?arc(r0,middle,0)+arc(r0,a,0):'')+'Z';
      hint(el('path',{class:'sunburst-segment',d,fill:tint,stroke:'#fff','stroke-width':1.3}),name(item));
      const r=(r0+r1)/2,span=r*(b-a),thickness=r1-r0;
      if(p.labels&&span>18&&thickness>14){
        const tangential=span>thickness&&b-a<Math.PI;
        let angle=middle*180/Math.PI+(tangential?90:0);
        angle=((angle+450)%180)-90;
        const [x,y]=point(r,middle),width=tangential?2*r*Math.sin((b-a)*.39):thickness-4;
        const max=Math.floor(width/5.9);
        const label=o.labelCategory===false?fmt(item.size):item.name;
        if(max>1)tick(x,y+3,trim(label,max),'middle',{transform:'rotate('+angle+' '+x+' '+y+')',
          fill:treeInk(tint),'font-weight':600,'font-size':10,'pointer-events':'none'});
      }
      if(item.children.length)draw(item,a,b,level+1,tint);
      a=b;
    }
  };
  draw(root,-Math.PI/2,1.5*Math.PI,0,null);
}
