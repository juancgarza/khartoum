"use strict";
function readDepthKind(plot,group){
  const type=plot.localName,value=key=>attr(child(plot,key),'val');
  if(type==='surfaceChart'||type==='surface3DChart'){
    const mesh=flag(child(plot,'wireframe'),'val');
    return type==='surfaceChart'?mesh?'wireContour':'contour':mesh?'wire3D':'surface3D';
  }
  if(!type.endsWith('3DChart'))return null;
  let family=type.slice(0,-7);
  if(family==='bar'&&value('barDir')==='col')family='column';
  const groupName=family==='bar'&&group==='standard'?'clustered':group;
  const kind=depthKinds.find(o=>o[2]===family&&(!o[3]||o[3]===(groupName||'standard')));
  if(!kind)throw Error('Unsupported 3-D chart');
  return kind[0];
}
function readChartView(chart,p){
  const source=child(chart,'view3D'),view=chartView(p);
  if(source){
    for(const [tag,key] of [['rotX','tilt'],['rotY','turn'],['hPercent','height'],['depthPercent','depth'],['perspective','perspective']]){
      const el=child(source,tag);if(!el)continue;
      const value=Number(attr(el,'val').replace(/%$/,''));
      if(Number.isInteger(value))view[key]=value;
    }
    if(child(source,'rAngAx'))view.parallel=flag(child(source,'rAngAx'),'val');
  }
  p.view=view;
}
function writeChartView(chart,p){
  const v=chartView(p),parent=chartTag(chart,'view3D');
  chartTag(parent,'rotX',v.tilt);chartTag(parent,'hPercent',v.height);
  chartTag(parent,'rotY',v.turn);chartTag(parent,'depthPercent',v.depth);
  chartTag(parent,'rAngAx',v.parallel?1:0);chartTag(parent,'perspective',v.perspective);
  if(!isRoundPlot(p.kind))for(const name of ['floor','sideWall','backWall']){
    const wall=chartTag(chart,name);
    chartTag(wall,'thickness',0);
    drawNode(chartTag(wall,'spPr'),'a:noFill');
  }
}
function writeDepthAxis(area){
  const axis=chartTag(area,'serAx');
  chartTag(axis,'axId',103);chartTag(chartTag(axis,'scaling'),'orientation','minMax');
  chartTag(axis,'delete',0);chartTag(axis,'axPos','b');
  chartTag(axis,'majorTickMark','none');chartTag(axis,'minorTickMark','none');
  chartTag(axis,'tickLblPos','nextTo');chartTag(axis,'crossAx',102);chartTag(axis,'crosses','autoZero');
}
