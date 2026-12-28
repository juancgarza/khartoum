"use strict";
const cxNode=(parent,tag,options={},text)=>drawNode(parent,'cx:'+tag,options,text);
function cxText(parent,caption,formula){
  const source=cxNode(cxNode(parent,'tx'),'txData');
  if(formula)cxNode(source,'f',{},formula);
  if(caption||!formula)cxNode(source,'v',{},caption);
}
function cxFill(parent,color){
  const fill=drawNode(cxNode(parent,'spPr'),'a:solidFill');
  drawNode(fill,'a:srgbClr',{val:color.substring(1).toUpperCase()});
}
function cxLayout(parent,p){
  const m=p.modern||{};
  if(p.kind==='funnel')return;
  const layout=cxNode(parent,'layoutPr');
  if(treePlot(p))cxNode(layout,'parentLabelLayout',{val:m.parent||'banner'});
  if(p.kind==='waterfall'){
    cxNode(layout,'visibility',{connectorLines:+(m.connectors!==false)});
    const list=cxNode(layout,'subtotals');
    for(const val of m.totals||[])if(val<chartShape(p).points)cxNode(list,'idx',{val});
  }else if(p.kind==='boxWhisker'){
    cxNode(layout,'visibility',{meanLine:+!!m.meanLine,meanMarker:+(m.meanMarker!==false),
      nonoutliers:+!!m.inner,outliers:+(m.outliers!==false)});
    cxNode(layout,'statistics',{quartileMethod:m.quartile||'exclusive'});
  }else if(binPlot(p)){
    if(m.mode==='category'){cxNode(layout,'aggregation');return}
    const bins=cxNode(layout,'binning',{intervalClosed:m.closed||'r',underflow:m.underflow,overflow:m.overflow});
    if(m.mode==='width')cxNode(bins,'binSize',{},m.width);
    if(m.mode==='count')cxNode(bins,'binCount',{},m.count);
  }
}
function cxAxis(parent,id,title,gap){
  const axis=cxNode(parent,'axis',{id});
  if(id===0)cxNode(axis,'catScaling',{gapWidth:gap});
  else cxNode(axis,'valScaling',id===2?{min:0,max:1}:{});
  if(title)cxText(cxNode(axis,'title'),title);
  if(id===2)cxNode(axis,'units',{unit:'percentage'});
  if(id===1)cxNode(axis,'majorGridlines');
  cxNode(axis,'tickLabels');
}
function extendedChartPart(ctx,p,data,id){
  const doc=newDocument('cx:chartSpace',drawNS.cx),root=doc.documentElement;
  const dimensions=cxNode(root,'chartData'),chart=cxNode(root,'chart');
  const m=p.modern||{},names=new Map(),direct=range=>chartReference(data.sourceSheet,range);
  const alias=range=>{
    const formula=direct(range);
    if(!names.has(formula)){
      const name='_xlchart.v'+id+'.'+names.size;
      ctx.chartNames.push({name,formula,hidden:true});
      names.set(formula,name);
    }
    return names.get(formula);
  };
  if(p.title)cxText(cxNode(chart,'title',{pos:'t',align:'ctr',overlay:0}),p.title);
  const area=cxNode(chart,'plotArea'),region=cxNode(area,'plotAreaRegion');
  const layoutId=binPlot(p)?'clusteredColumn':p.kind,uniqueId=()=>'{'+newDocumentId().replace(/^(.{8})(.{4})(.{4})(.{4})(.{12})$/,'$1-$2-$3-$4-$5').toUpperCase()+'}';
  const orientation=p.byRow?{dir:'row'}:{};
  for(const [j,item] of data.series.entries()){
    const row=cxNode(dimensions,'data',{id:j});
    if(data.category)cxNode(cxNode(row,'strDim',{type:'cat'}),'f',orientation,alias(data.category));
    cxNode(cxNode(row,'numDim',{type:treePlot(p)?'size':'val'}),'f',orientation,alias(item.range));
    const series=cxNode(region,'series',{layoutId,uniqueId:uniqueId()});
    if(item.header||m.names?.[j])cxText(series,item.name,item.header&&alias(item.header));
    cxFill(series,item.color);
    const pointColors=m.colors?.slice()||[];
    if(p.kind==='funnel'&&m.vary)for(let i=0;i<data.points;i++)pointColors[i]??=data.colors[i%data.colors.length];
    if(j===0)pointColors.forEach((color,idx)=>{if(color&&idx<data.points)cxFill(cxNode(series,'dataPt',{idx}),color)});
    if(p.labels){
      const labels=cxNode(series,'dataLabels',{pos:p.kind==='waterfall'?'outEnd':treePlot(p)?'ctr':null});
      cxNode(labels,'visibility',{seriesName:0,categoryName:+(treePlot(p)&&m.labelCategory!==false),
        value:+(!treePlot(p)||!!m.labelValue)});
    }
    cxNode(series,'dataId',{val:j});cxLayout(series,p);
    if(p.kind==='pareto')cxNode(series,'axisId',{},1);
  }
  if(p.kind==='pareto'){
    const line=cxNode(region,'series',{layoutId:'paretoLine',ownerIdx:0,uniqueId:uniqueId()});
    cxNode(line,'axisId',{},2);
  }
  if(!treePlot(p)){
    const standard=p.kind==='funnel' ? .22:p.kind==='waterfall' ? .48:p.kind==='boxWhisker' ? .7:0;
    cxAxis(area,0,p.xTitle,m.gap??standard);
    if(p.kind!=='funnel')cxAxis(area,1,p.yTitle);
    if(p.kind==='pareto')cxAxis(area,2);
  }
  if(p.legend)cxNode(chart,'legend',{pos:'b',align:'ctr',overlay:0});
  return doc;
}
function writeExtendedChart(ctx,drawing,rels,plot,id){
  const p=linkedPlot(ctx.s,plot),data=plotData(ctx.s,p,true);
  const part='xl/charts/chartEx'+id+'.xml',rId='kh'+(rels.documentElement.childElementCount+1);
  xmlChild(rels.documentElement,'Relationship',{Id:rId,Type:'http://schemas.microsoft.com/office/2014/relationships/chartEx',Target:'../'+part.slice(3)});
  xmlChild(ctx.types.documentElement,'Override',{PartName:'/'+part,ContentType:'application/vnd.ms-office.chartex+xml'});
  savePart(ctx.files,part,extendedChartPart(ctx,p,data,id));
  const anchor=chartAnchor(ctx,drawing,p);
  const alternate=sliceElement(anchor,nsMarkup,'mc:AlternateContent');
  const funnel=p.kind==='funnel',prefix=funnel?'cx2':'cx1';
  const choice=sliceElement(alternate,nsMarkup,'mc:Choice',{Requires:prefix});
  choice.setAttributeNS('http://www.w3.org/2000/xmlns/','xmlns:'+prefix,
    'http://schemas.microsoft.com/office/drawing/2015/'+(funnel?'10/21':'9/8')+'/chartex');
  const frame=drawNode(choice,'xdr:graphicFrame',{macro:''}),props=drawNode(frame,'xdr:nvGraphicFramePr');
  drawNode(props,'xdr:cNvPr',{...drawingIdentity(p,id,'Chart'),descr:p.title||undefined});
  drawNode(props,'xdr:cNvGraphicFramePr');
  const transform=drawNode(frame,'xdr:xfrm');
  drawNode(transform,'a:off',{x:0,y:0});drawNode(transform,'a:ext',{cx:0,cy:0});
  const graphic=drawNode(frame,'a:graphic'),info=drawNode(graphic,'a:graphicData',{uri:drawNS.cx});
  drawNode(info,'cx:chart',{'r:id':rId});
  writeChartFallback(ctx,rels,sliceElement(alternate,nsMarkup,'mc:Fallback'),p,id);
  drawNode(anchor,'xdr:clientData',{fPrintsWithSheet:p.print===false?0:null});
}
