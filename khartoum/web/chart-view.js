"use strict";
// Column charts with grouping="standard" compare rows along the depth
// axis. Clustered and stacked charts have a single plane of extruded bars.
const depthKinds=[
  ['column3D','3-D column','column','standard',true],
  ['clusteredColumn3D','3-D clustered column','column','clustered'],
  ['stackedColumn3D','3-D stacked column','column','stacked'],
  ['percentColumn3D','3-D 100% stacked column','column','percentStacked'],
  ['bar3D','3-D clustered bar','bar','clustered'],
  ['stackedBar3D','3-D stacked bar','bar','stacked'],
  ['percentBar3D','3-D 100% stacked bar','bar','percentStacked'],
  ['line3D','3-D line','line','standard',true],
  ['area3D','3-D area','area','standard',true],
  ['stackedArea3D','3-D stacked area','area','stacked'],
  ['percentArea3D','3-D 100% stacked area','area','percentStacked'],
  ['pie3D','3-D pie','pie'],
  ['surface3D','3-D surface','surface','standard',true],
  ['wire3D','Wireframe 3-D surface','surface','standard',true],
  ['contour','Contour','surface','standard',true],
  ['wireContour','Wireframe contour','surface','standard',true]
];
const depthKind=kind=>depthKinds.find(k=>k[0]===kind);
const surfacePlot=p=>depthKind(p.kind)?.[2]==='surface';
const contourPlot=p=>p.kind==='contour'||p.kind==='wireContour';
const wirePlot=p=>p.kind==='wire3D'||p.kind==='wireContour';
function chartView(p){
  const flat=contourPlot(p),pie=p.kind==='pie3D';
  return {tilt:flat?90:pie?32:surfacePlot(p)?28:18,turn:flat||pie?0:22,
    depth:100,height:100,parallel:true,perspective:30,...p.view};
}
function checkChartView(p){
  const v=p.view;
  if(v!=null){
    if(!depthKind(p.kind)||typeof v!=='object'||Array.isArray(v)||v.parallel!=null&&typeof v.parallel!=='boolean')
      throw Error('Invalid 3-D chart settings.');
    for(const [key,label,min,max] of [['tilt','Tilt',-90,90],['turn','Rotation',0,360],
      ['depth','Depth',20,2000],['height','Height',5,500],['perspective','Perspective',0,240]]){
      if(v[key]!=null&&(!Number.isInteger(v[key])||v[key]<min||v[key]>max))
        throw Error(label+' must be a whole number from '+min+' to '+max+'.');
    }
  }
  if(surfacePlot(p)){
    const {points,series}=chartShape(p);
    if(points<2||series<2||points*series>4096)throw Error('For a surface, use at least two categories and two series with up to 4,096 values.');
  }
}
function viewOptions(original,labels){
  const panel=element('details','chart-options view-options'),title=element('summary','','3-D rotation and scale');
  const input=(name,low,high)=>{
    const el=textInput(name,'','number');el.min=low;el.max=high;return el;
  };
  const tilt=input('Tilt',-90,90),turn=input('Rotation',0,360),depth=input('Depth',20,2000),
    height=input('Height',5,500),perspective=input('Perspective',0,120),parallel=checkBox('Right angle axes');
  perspective.step='.5';
  const dims=group(labelled('Depth (%)',[depth]),labelled('Height (%)',[height]));
  const camera=group(parallel.row,labelled('Perspective (°)',[perspective]));
  panel.append(title,group(labelled('Tilt (°)',[tilt]),labelled('Rotation (°)',[turn])),dims,camera);
  let previous;
  function read(p){
    delete p.view;
    panel.hidden=!depthKind(p.kind)||contourPlot(p);
    labels.row.hidden=surfacePlot(p);
    if(surfacePlot(p))p.labels=false;
    if(panel.hidden){
      if(contourPlot(p)&&p.kind===original.kind&&original.view)p.view=original.view;
      return;
    }
    if(previous!==p.kind){
      const initial=chartView(p.kind===original.kind?original:p);
      tilt.value=initial.tilt;turn.value=initial.turn;
      depth.value=initial.depth;height.value=initial.height;
      parallel.el.checked=initial.parallel;perspective.value=initial.perspective/2;
      previous=p.kind;
    }
    const pie=p.kind==='pie3D';
    camera.hidden=pie;dims.hidden=pie;
    perspective.disabled=parallel.el.checked;
    p.view={tilt:+tilt.value,turn:+turn.value,depth:+depth.value,height:+height.value,
      parallel:parallel.el.checked,perspective:2*+perspective.value};
  }
  return {panel,read};
}
function chartShade(hex,amount){
  return '#'+[1,3,5].map(i=>{
    const value=parseInt(hex.slice(i,i+2),16);
    return Math.round(value+(amount<0?value:255-value)*amount).toString(16).padStart(2,'0');
  }).join('');
}
function chartCamera(p,x,y,w,h){
  const view=chartView(p);
  const radians=t=>t*Math.PI/180;
  const horizontal=radians(view.turn),vertical=radians(view.tilt);
  const cos=Math.cos(horizontal),sin=Math.sin(horizontal),pitch=Math.sin(vertical),rise=Math.cos(vertical);
  const height=.60*view.height/100,depth=view.depth/100*(depthKind(p.kind)[4]?.65:.16);
  const k=Math.sin(radians(view.perspective/2))/Math.hypot(1,height,depth);
  const camera=(a,b,c)=>{
    const X=a-.5,Y=height*(b-.5),Z=depth*(c-.5);
    const distance=cos*Z-sin*X;
    const behind=distance*rise-pitch*Y;
    const perspective=view.parallel?1:1/(1+behind*k);
    const left=(cos*X+sin*Z)*perspective;
    const up=view.parallel?Y+pitch*cos*Z:(rise*Y+pitch*distance)*perspective;
    return [left,-up,behind];
  };
  const corners=seq(8).map(i=>camera(i&1,(i>>1)&1,i>>2));
  const bounds=i=>{
    const v=corners.map(point=>point[i]),lo=Math.min(...v);
    return [lo,Math.max(...v)-lo||1];
  };
  const [u,du]=bounds(0),[v,dv]=bounds(1);
  const project=(a,b,c)=>{
    const [left,down,z]=camera(a,b,c);
    return [x+(left-u)/du*w,y+(down-v)/dv*h,z];
  };
  return {project,nearX:sin<0?0:1,nearZ:cos<0?1:0,side:cos<0?1:0,above:pitch>=0};
}
function pathPoints(points,closed=true){
  return 'M'+points.map(([x,y])=>Number(x.toFixed(2))+','+Number(y.toFixed(2))).join('L')+(closed?'Z':'');
}
