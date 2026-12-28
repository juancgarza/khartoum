"use strict";
// DrawingML charts remain linked to worksheet ranges. Use DOM textContent
// for cached titles, labels and sheet names even when they contain XML markup.
const drawNS={
  xdr:'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
  a:'http://schemas.openxmlformats.org/drawingml/2006/main',
  cx:'http://schemas.microsoft.com/office/drawing/2014/chartex',
  c:'http://schemas.openxmlformats.org/drawingml/2006/chart'
};
const emu=9525;
function drawNode(parent,name,attrs={},text){
  const node=parent.ownerDocument.createElementNS(drawNS[name.split(':')[0]],name);
  for(const [key,value] of Object.entries(attrs)){
    if(value==null)continue;
    if(key.startsWith('r:'))node.setAttributeNS(nsRel,key,value);
    else node.setAttribute(key,String(value));
  }
  if(text!=null)node.textContent=String(text);
  parent.append(node);
  return node;
}
function chartTag(parent,name,val){
  return drawNode(parent,'c:'+name,{val});
}
function chartReference(s,range){
  const addr=(x,y)=>'$'+col(x)+'$'+(y+1);
  return "'"+s.name.replaceAll("'","''")+"'!"+addr(...range)+(range.length===4?':'+addr(...range.slice(2)):'');
}
function chartCache(parent,s,range,items,numeric){
  const prefix=numeric?'num':'str';
  const refNode=chartTag(parent,prefix+(range?'Ref':'Lit'));
  if(range)drawNode(refNode,'c:f',{},chartReference(s,range));
  const cache=range?chartTag(refNode,prefix+'Cache'):refNode;
  if(numeric)drawNode(cache,'c:formatCode',{},'General');
  chartTag(cache,'ptCount',items.length);
  items.forEach((value,idx)=>{
    if(value==null||numeric&&!Number.isFinite(value))return;
    const node=drawNode(cache,'c:pt',{idx});
    drawNode(node,'c:v',{},value);
  });
}
function writeCategoryLevels(labels,s,data,depth){
  const refs=chartTag(labels,'multiLvlStrRef');
  drawNode(refs,'c:f',{},chartReference(s,data.category));
  const cache=chartTag(refs,'multiLvlStrCache');
  chartTag(cache,'ptCount',data.paths.length);
  // The innermost labels appear first in the DrawingML cache.
  for(let j=depth-1;j>=0;j--){
    const level=chartTag(cache,'lvl');
    data.paths.forEach((path,i)=>{
      if(path[j]==null)return;
      if(j!==depth-1&&i&&path.slice(0,j+1).every((v,k)=>data.paths[i-1][k]===v))return;
      drawNode(drawNode(level,'c:pt',{idx:i}),'c:v',{},path[j]);
    });
  }
}
function writeChartTitle(chart,title){
  const parent=chartTag(chart,'title'),tx=chartTag(parent,'tx'),rich=chartTag(tx,'rich');
  drawNode(rich,'a:bodyPr');drawNode(rich,'a:lstStyle');
  const para=drawNode(rich,'a:p'),run=drawNode(para,'a:r');
  const fmt=drawNode(run,'a:rPr',{lang:'en-US',sz:1350,b:1});
  drawNode(drawNode(fmt,'a:solidFill'),'a:srgbClr',{val:'17372F'});
  drawNode(run,'a:t',{},title);
  chartTag(parent,'layout');chartTag(parent,'overlay',0);
}
function writeSeriesColor(parent,color,line=false){
  const props=chartTag(parent,'spPr');
  const fill=line?drawNode(props,'a:ln',{w:25400}):props;
  drawNode(drawNode(fill,'a:solidFill'),'a:srgbClr',{val:color.slice(1).toUpperCase()});
  if(!line)drawNode(drawNode(props,'a:ln'),'a:noFill');
}
function writeChartAxis(plot,id,cross,pos,numeric,primary,title,secondary=false,percent=false){
  const axis=chartTag(plot,numeric?'valAx':'catAx');
  chartTag(axis,'axId',id);
  chartTag(chartTag(axis,'scaling'),'orientation','minMax');
  chartTag(axis,'delete',secondary&&primary?1:0);chartTag(axis,'axPos',pos);
  if(!primary&&!secondary)chartTag(axis,'majorGridlines');
  if(title)writeChartTitle(axis,title);
  if(numeric)drawNode(axis,'c:numFmt',{formatCode:percent?'0%':'General',sourceLinked:percent?0:1});
  chartTag(axis,'majorTickMark','none');chartTag(axis,'minorTickMark','none');
  chartTag(axis,'tickLblPos',secondary?'high':'low');chartTag(axis,'crossAx',cross);chartTag(axis,'crosses',secondary?'max':'autoZero');
  if(!numeric){
    chartTag(axis,'auto',1);chartTag(axis,'lblAlgn','ctr');chartTag(axis,'lblOffset',100);
  }else if(!primary)chartTag(axis,'crossBetween','between');
}
function excelChartPart(s,p,valuesOnly,reports){
  p=linkedPlot(s,p);
  const data=plotData(s,p,true),doc=newDocument('c:chartSpace',drawNS.c),root=doc.documentElement;
  s=data.sourceSheet;
  const {family,stack,percent,group}=chartKind(p.kind);
  const depth=depthKind(p.kind),surface=surfacePlot(p);
  const round=isRoundPlot(p.kind),bar=family==='bar',xy=xyPlot(p);
  chartTag(root,'lang','en-US');chartTag(root,'roundedCorners',0);
  const view=p.pivot&&model.pivots?.[book.sheets.indexOf(s)]?.find(v=>v.name===p.pivot);
  const report=view&&reports?.get(view);
  if(report&&!valuesOnly){
    const pivot=chartTag(root,'pivotSource');
    const filename=book.name.replace(/[\[\]\\/]/g,'_')+'.xlsx';
    drawNode(pivot,'c:name',{},'['+filename+']'+s.name+'!'+report);
    chartTag(pivot,'fmtId',0);
  }
  const chart=chartTag(root,'chart');
  if(p.title)writeChartTitle(chart,p.title);
  chartTag(chart,'autoTitleDeleted',p.title?0:1);
  if(depth)writeChartView(chart,p);
  const area=chartTag(chart,'plotArea');chartTag(area,'layout');
  const plans=comboSeries(p,data.series.length),groups=new Map();
  for(const [j,{kind,secondary}] of plans.entries()){
    const key=kind+Number(secondary);
    if(!groups.has(key))groups.set(key,{kind,secondary,indices:[]});
    groups.get(key).indices.push(j);
  }
  const ordered=Array.from(groups.values()).sort((a,b)=>Number(a.secondary)-Number(b.secondary));
  for(const {kind,secondary,indices} of ordered){
    const type=kind==='column'?'bar':kind;
    const plot=chartTag(area,type+(depth&&!contourPlot(p)?'3DChart':'Chart'));
    const line=type==='line',radar=type==='radar',stock=type==='stock';
    const scatter=type==='scatter',bubble=type==='bubble';
    if(type==='bar'){
      chartTag(plot,'barDir',bar?'bar':'col');
      chartTag(plot,'grouping',depth||stack?group:'clustered');
    }else if(scatter){
      const style=p.connect==='smooth'?'smooth':p.connect==='straight'?'line':'';
      chartTag(plot,'scatterStyle',style?style+(p.markers===false?'':'Marker'):'marker');
    }
    else if(radar)chartTag(plot,'radarStyle',p.kind==='filledRadar'?'filled':'marker');
    else if(line||type==='area')chartTag(plot,'grouping',group);
    if(surface)chartTag(plot,'wireframe',wirePlot(p)?1:0);
    else if(!stock)chartTag(plot,'varyColors',round?1:0);
    for(const k of indices){
      const g=data.series[k],ser=chartTag(plot,'ser');
      chartTag(ser,'idx',k);chartTag(ser,'order',k);
      const tx=chartTag(ser,'tx');
      if(g.header)chartCache(tx,s,g.header,[g.name],false);
      else drawNode(tx,'c:v',{},g.name);
      if(scatter&&!p.connect||stock)drawNode(drawNode(chartTag(ser,'spPr'),'a:ln'),'a:noFill');
      else if(!round)writeSeriesColor(ser,g.color,line&&!depth||scatter||p.kind==='radar');
      if(line&&!depth||scatter||radar||stock){
        const marker=chartTag(ser,'marker');
        const hide=stock&&!(indices.length===3&&k===2)||scatter&&p.markers===false;
        chartTag(marker,'symbol',hide?'none':stock?'dash':'circle');
        if(!hide)chartTag(marker,'size',5);
        writeSeriesColor(marker,g.color);
      }
      if(round)g.data.forEach((_,idx)=>{
        const pt=chartTag(ser,'dPt');chartTag(pt,'idx',idx);writeSeriesColor(pt,data.colors[idx%data.colors.length]);
      });
      writeChartStatistics(ser,p.analysis?.[k],g.analysis,bar);
      const labels=chartTag(ser,xy?'xVal':'cat');
      if(p.categoryLevels)writeCategoryLevels(labels,s,data,p.categoryLevels);
      else chartCache(labels,s,g.xRange||data.category,xy?g.xData||data.xData:data.labelCache||data.categories,xy);
      chartCache(chartTag(ser,xy?'yVal':'val'),s,g.range,g.data,true);
      if(bubble)chartCache(chartTag(ser,'bubbleSize'),s,g.sizeRange,g.sizes,true);
      if(line&&!depth||scatter)chartTag(ser,'smooth',p.connect==='smooth'?1:0);
    }
    if(p.labels&&!surface){
      const labels=chartTag(plot,'dLbls');
      chartTag(labels,'showLegendKey',0);chartTag(labels,'showVal',round?0:1);
      chartTag(labels,'showCatName',0);chartTag(labels,'showSerName',0);chartTag(labels,'showPercent',round?1:0);
    }
    if(type==='bar'&&stack&&!depth)chartTag(plot,'overlap',100);
    if(depth&&!round&&!surface)chartTag(plot,'gapDepth',120);
    if(surface){
      const colors=surfaceBands(data).colors;
      const bands=chartTag(plot,'bandFmts');
      colors.forEach((color,i)=>{
        const band=chartTag(bands,'bandFmt');chartTag(band,'idx',i);
        writeSeriesColor(band,color,wirePlot(p));
      });
    }
    if(stock){
      chartTag(plot,'hiLowLines');
      if(indices.length===4){
        const bars=chartTag(plot,'upDownBars');
        chartTag(bars,'gapWidth',125);
        writeSeriesColor(chartTag(bars,'upBars'),data.series[1].color);
        writeSeriesColor(chartTag(bars,'downBars'),data.series[2].color);
      }
    }
    if(bubble){
      chartTag(plot,'bubbleScale',100);chartTag(plot,'showNegBubbles',0);chartTag(plot,'sizeRepresents','area');
    }
    if(p.angle)chartTag(plot,'firstSliceAng',p.angle);
    if(kind==='doughnut')chartTag(plot,'holeSize',p.hole??65);
    if(!round){
      chartTag(plot,'axId',secondary?201:101);chartTag(plot,'axId',secondary?202:102);
      if(depth?.[4])chartTag(plot,'axId',103);
    }
  }
  if(!round){
    const pct=axis=>percent||plans.every((plan,j)=>plan.secondary!==axis||data.series[j].percent);
    writeChartAxis(area,101,102,bar?'l':'b',xy,true,bar?p.yTitle:p.xTitle);
    writeChartAxis(area,102,101,bar?'b':'l',true,false,bar?p.xTitle:p.yTitle,false,pct(false));
    if(depth?.[4])writeDepthAxis(area);
    if(plans.some(o=>o.secondary)){
      writeChartAxis(area,201,202,'b',false,true,null,true);
      writeChartAxis(area,202,201,'r',true,false,p.secondaryTitle,true,pct(true));
    }
  }
  if(p.legend){
    const legend=chartTag(chart,'legend');
    chartTag(legend,'legendPos',round?'r':'b');chartTag(legend,'overlay',0);
  }
  chartTag(chart,'plotVisOnly',1);chartTag(chart,'dispBlanksAs','gap');chartTag(chart,'showDLblsOverMax',0);
  return doc;
}
function budgetPlotDefinitions(){
  return [
    {...defaultPlot,l:0,t:0,r:6,d:10,kind:'column',x:0,y:13,width:530,height:285,title:'Monthly expenses',byRow:true,fields:[0,9,10]},
    {...defaultPlot,l:0,t:0,r:7,d:8,kind:'doughnut',x:4,y:13,width:428,height:285,title:'Expense breakdown',fields:[0,7]}
  ];
}
function drawingIdentity(p,id,kind){
  return {id,name:p.objectName||kind+' '+id,hidden:p.hidden?1:null};
}
function readDrawingIdentity(p,nv){
  if(!nv)return;
  const label=attr(nv,'name');
  if(label&&validDrawingIdentity({objectName:label}))p.objectName=label;
  if(flag(nv,'hidden'))p.hidden=true;
}
function writeExcelCharts(ctx,valuesOnly,reports){
  const {s,i,xml,files,types}=ctx;
  const plots=[...(s.charts?budgetPlotDefinitions():[]),...(s.plots||[])];
  const controls=valuesOnly?[]:s.slicers||[];
  if(!plots.length&&!s.drawings?.length&&!controls.length&&!s.controls?.length&&!s.shapes?.length)return;
  const path='xl/drawings/drawing'+(i+1)+'.xml',doc=newDocument('xdr:wsDr',drawNS.xdr);
  const relations=newDocument('Relationships',nsPackage);
  sheetTag(xml,'drawing',{'r:id':addRelationship(ctx,'drawing','../'+path.slice(3))});
  contentType(types,path,'drawing');
  const reserved=worksheetDrawingNames(s);
  const named=(p,label)=>p.objectName?p:{...p,objectName:availableDrawingName(reserved,label)};
  plots.forEach((plot,j)=>{
    const id=1+i*100+j,p=named(plot,'Chart '+id);
    if(modernPlot(p)){writeExtendedChart(ctx,doc,relations,p,id);return}
    const part='xl/charts/chart'+id+'.xml',rId=addRelationship({rels:relations},'chart','../'+part.slice(3));
    contentType(types,part,'drawingml.chart');
    savePart(files,part,excelChartPart(s,p,valuesOnly,reports));
    const anchor=chartAnchor(ctx,doc,p);
    const frame=drawNode(anchor,'xdr:graphicFrame',{macro:''}),props=drawNode(frame,'xdr:nvGraphicFramePr');
    drawNode(props,'xdr:cNvPr',{...drawingIdentity(p,id,'Chart'),descr:p.title||undefined});
    drawNode(props,'xdr:cNvGraphicFramePr');
    const transform=drawNode(frame,'xdr:xfrm');
    drawNode(transform,'a:off',{x:0,y:0});drawNode(transform,'a:ext',{cx:0,cy:0});
    const graphic=drawNode(frame,'a:graphic'),data=drawNode(graphic,'a:graphicData',{uri:drawNS.c});
    drawNode(data,'c:chart',{'r:id':rId});
    drawNode(anchor,'xdr:clientData',{fPrintsWithSheet:p.print===false?0:null});
  });
  for(const [j,p] of (s.drawings||[]).entries()){
    const id=1+i*100+plots.length+j;
    writePictureDrawing(ctx,doc,relations,named(p,'Picture '+id),id);
  }
  for(const [j,control] of controls.entries())writeSlicerDrawing(doc,control,1+i*100+plots.length+(s.drawings?.length||0)+j);
  for(const [j,p] of (s.shapes||[]).entries())writePresetShape(ctx,doc,relations,p,1000000+i*1024+j,valuesOnly);
  for(const [j,p] of (s.controls||[]).entries())controlDrawing(ctx,doc,p,j);
  savePart(files,path,doc);
  if(relations.documentElement.childElementCount)savePart(files,relFile(path),relations);
}

function localChartRange(node,s,refs){
  return chartRangeText(firstTag(node,'f')?.textContent,s,refs);
}
function chartRangeText(formula,s,refs){
  if(!formula)return null;
  const at=formula.lastIndexOf('!');
  if(at>=0){
    const sheetName=formula.slice(0,at).replace(/^'|'$/g,'').replaceAll("''","'");
    if(!sheetName||/[\[\]]/.test(sheetName))throw Error('External chart source');
    refs.set(sliceKey(sheetName),sheetName);
  }else refs.set(sliceKey(s.name),s.name);
  return rangeOf(formula.slice(at+1));
}
function readChartPosition(anchor,s){
  const from=child(anchor,'from'),to=child(anchor,'to'),ext=child(anchor,'ext');
  const coord=(part,k)=>Number(child(part,k)?.textContent??0);
  const x=coord(from,'col'),y=coord(from,'row');
  const pixels=(k,sizes,base)=>{
    const at=coord(from,k),end=coord(to,k);
    if(end-at>4096||end-at<0)return 0;
    let sum=(coord(to,k+'Off')-coord(from,k+'Off'))/emu;
    for(let i=at;i<end;i++)sum+=sizes?.[i]||base;
    return sum;
  };
  const dx=Math.round(coord(from,'colOff')/emu),dy=Math.round(coord(from,'rowOff')/emu);
  const w=ext?+attr(ext,'cx')/emu:pixels('col',s.widths,64),h=ext?+attr(ext,'cy')/emu:pixels('row',s.heights,20);
  return {x,y,...(dx===4||dx===0&&!ext?{}:{dx}),...(dy===4||dy===0&&!ext?{}:{dy}),width:Math.max(280,Math.min(2400,Math.round(w)||580)),height:Math.max(200,Math.min(1600,Math.round(h)||308))};
}
function readExcelPlot(xml,anchor,s,warnings){
  const chart=firstTag(xml,'chart'),area=child(chart,'plotArea');
  const plots=Array.from(area.children).filter(el=>el.localName.endsWith('Chart'));
  if(!plots.length)throw Error('Missing chart');
  const val=el=>attr(el,'val'),axisId=el=>val(child(el,'axId'));
  const secondary=new Set(childrenNamed(area,'valAx').filter(ax=>val(child(ax,'axPos'))==='r').map(axisId));
  const series=[],refs=new Map();
  let labels=false;
  for(const plot of plots){
    const group=val(child(plot,'grouping'));
    let kind=plot.localName.replace('Chart','');
    if(kind==='bar'&&val(child(plot,'barDir'))==='col')kind='column';
    if(kind==='radar'&&val(child(plot,'radarStyle'))==='filled')kind='filledRadar';
    kind=readDepthKind(plot,group)||groupedKind(kind,group);
    if(plots.length>1&&!comboKinds.some(([k])=>k===kind))throw Error('Unsupported chart combination');
    const right=childrenNamed(plot,'axId').some(el=>secondary.has(val(el)));
    const xy=kind==='scatter'||kind==='bubble';
    const settings=child(plot,'dLbls');
    labels||=flag(child(settings,'showVal'),'val')||flag(child(settings,'showPercent'),'val');
    for(const ser of childrenNamed(plot,'ser')){
      const rgb=val(firstTag(child(ser,'spPr'),'srgbClr')||firstTag(child(ser,'marker'),'srgbClr'));
      const color=/^[A-Fa-f0-9]{6}$/.test(rgb)?'#'+rgb.toLowerCase():null;
      series.push({kind,secondary:right,color,analysis:readChartStatistics(ser,kind==='bar',warnings),order:+val(child(ser,'order')),
        value:localChartRange(child(ser,xy?'yVal':'val'),s,refs),
        labels:localChartRange(child(ser,xy?'xVal':'cat'),s,refs),
        name:child(child(ser,'tx'),'v')?.textContent?.slice(0,512),
        title:localChartRange(child(ser,'tx'),s,refs),
        size:kind==='bubble'?localChartRange(child(ser,'bubbleSize'),s,refs):null});
    }
  }
  series.sort((a,b)=>a.order-b.order);
  const kind=plots.length>1?'combo':series[0]?.kind;
  if(!series.length||series.some(src=>!src.value))throw Error('Missing series reference');
  const start=series[0],v=start.value;
  const byRow=v[0]!==v[2]||v[1]===v[3]&&(start.title?.[0]===v[0]-1||series.length>1&&series[1].value[0]===v[0]);
  const valueDim=byRow?0:1,fieldDim=1-valueDim;
  let header=series.every(({value,title})=>title&&title[valueDim]===value[valueDim]-1&&title[fieldDim]===value[fieldDim]);
  const category=!!start.labels;
  if(series.length>16)throw Error('Too many series');
  const xy=kind==='scatter'||kind==='bubble',distinct=series.some(src=>String(src.labels)!==String(start.labels));
  if(!xy&&distinct)throw Error('Different series labels');
  if(kind==='bubble'&&series.some(item=>!item.size))throw Error('Missing bubble sizes');
  const ranges=[...(category?[start.labels]:[]),...series.flatMap(item=>item.size?[item.value,item.size]:[item.value])];
  const aligned=range=>range[fieldDim]===range[fieldDim+2]&&range[valueDim]===v[valueDim]&&range[valueDim+2]===v[valueDim+2];
  const depth=category&&!xy&&start.labels[valueDim]===v[valueDim]&&start.labels[valueDim+2]===v[valueDim+2]?
    start.labels[fieldDim+2]-start.labels[fieldDim]+1:1;
  if(depth>8)throw Error('Too many category levels');
  const labelRange=category&&!xy&&!aligned(start.labels)?start.labels:null;
  const mismatch=ranges.some(range=>range!==labelRange&&!aligned(range));
  const separate=xy&&(distinct||mismatch||series.some(o=>o.title)&&!header||
    new Set(ranges.map(r=>r[fieldDim])).size!==ranges.length||ranges.length-Number(category)>16);
  if(mismatch&&!separate)throw Error('Unaligned chart references');
  const primary=v[valueDim]-Number(header),last=v[valueDim+2],fields=ranges.map(r=>r[fieldDim]);
  if(depth>1)fields.splice(0,1,...seq(depth).map(j=>start.labels[fieldDim]+j));
  const min=Math.min(...fields),max=Math.max(...fields);
  const [l,t,r,d]=byRow?[primary,min,last,max]:[min,primary,max,last];
  const title=descendants(child(chart,'title'),'t').map(node=>node.textContent).join('').slice(0,250);
  const color=series[0].color||'#'+val(firstTag(firstTag(plots[0],'ser'),'srgbClr')).toLowerCase();
  const palette=Object.keys(palettes).find(key=>palettes[key][0]===color)||'Stable';
  const p={...defaultPlot,l,t,r,d,kind,byRow,header,category,title,legend:!!child(chart,'legend'),labels,palette,...readChartPosition(anchor,s)};
  if(depthKind(p.kind))readChartView(chart,p);
  if(series.some(s=>s.analysis)){
    if(allowsStatistics(p))p.analysis=series.map(s=>s.analysis);
    else warnings?.add('unsupported chart analysis options');
  }
  if(kind==='combo')p.combo=series.map(({kind,secondary})=>({kind,secondary}));
  if(series.some((s,j)=>s.color&&s.color!==palettes[palette][j%palettes[palette].length]))
    p.seriesColors=series.map(s=>s.color);
  for(const axis of Array.from(area.children).filter(n=>['catAx','valAx','dateAx'].includes(n.localName))){
    const text=descendants(child(axis,'title'),'t').map(n=>n.textContent).join('').slice(0,160);
    const pos=val(child(axis,'axPos'));
    if(text)p[pos==='r'?'secondaryTitle':pos==='l'?'yTitle':'xTitle']=text;
  }
  if(refs.size!==1)throw Error('Multiple chart source sheets');
  const name=refs.values().next().value;
  if(sliceKey(name)!==sliceKey(s.name))p.sheet=name;
  const pivot=child(firstTag(xml,'pivotSource'),'name')?.textContent?.split('!').at(-1);
  if(pivot&&validColumnName(pivot))p.pivot=pivot;
  if(isRoundPlot(kind)){
    const hole=parseInt(val(child(plots[0],'holeSize')),10),angle=+val(child(plots[0],'firstSliceAng'));
    if(kind==='doughnut'&&hole>=10&&hole<=90&&hole!==65)p.hole=hole;
    if(angle>0&&angle<=360)p.angle=angle;
  }
  if(kind==='scatter'){
    const style=val(child(plots[0],'scatterStyle'));
    const noLine=childrenNamed(plots[0],'ser').every(n=>child(child(child(n,'spPr'),'ln'),'noFill'));
    if(!noLine&&['line','lineMarker','smooth','smoothMarker'].includes(style)){
      p.connect=style.startsWith('smooth')?'smooth':'straight';
      if(!style.endsWith('Marker'))p.markers=false;
    }
  }
  if(separate){
    usePairs(p,series.map(({value,labels,title,size,name})=>({range:value,xRange:labels,
      ...(title?{header:title.slice(0,2)}:name?{name}:{}),...(size?{sizeRange:size}:{})})));
  }else{
    if(!header&&series.some(src=>src.name))p.seriesNames=series.map(src=>src.name||null);
    if(depth>1)p.categoryLevels=depth;
    else if(labelRange)p.labelRange=labelRange;
    if(fields.some((x,i)=>x-min!==i))p.fields=fields.map(x=>x-min);
  }
  validatePlot(p);
  return p;
}
function readExcelCharts(files,xml,rels,s,warnings,pictures,shapes,chartNames,controls,theme){
  const defaults=excelGridDefaults(s);
  for(const drawing of descendants(xml,'drawing')){
    const rel=rels.get(relAttr(drawing));
    if(!rel||rel.type!=='drawing'||rel.external){warnings.add('unsupported drawings');continue}
    const path=rel.target,doc=xmlPart(files,path,false);
    if(!doc){warnings.add('missing drawings');continue}
    const links=relationships(files,path);
    for(const anchor of doc.documentElement.children){
      const control=firstTag(anchor,'slicer')||firstTag(anchor,'timeslicer');
      if(control&&shapes){
        try{shapes.set(attr(control,'name'),readDrawingAnchor(anchor,s))}
        catch{warnings.add('invalid slicer positions')}
        continue;
      }
      if(controls?.size&&firstTag(anchor,'sp')&&controls.has(attr(firstTag(anchor,'cNvPr'),'id')))continue;
      const pic=child(anchor,'pic');
      if(pic){
        try{readPictureDrawing(anchor,pic,links,s,pictures,warnings)}catch{warnings.add('unsupported pictures')}
        continue;
      }
      if(readShapeDrawing(anchor,s,theme,warnings,defaults,links))continue;
      const ch=firstTag(anchor,'chart');
      const rel=ch&&links.get(relAttr(ch));
      if(!rel||!['chart','chartEx'].includes(rel.type)||rel.external){warnings.add('shapes or images');continue}
      if((s.plots?.length||0)>=64){warnings.add('extra charts');continue}
      try{
        const part=xmlPart(files,rel.target);
        const p=rel.type==='chartEx'?readExtendedChart(part,anchor,s,chartNames):readExcelPlot(part,anchor,s,warnings);
        readDrawingIdentity(p,firstTag(firstTag(anchor,'graphicFrame'),'cNvPr'));
        const client=child(anchor,'clientData');
        if(client?.hasAttribute('fPrintsWithSheet')&&!flag(client,'fPrintsWithSheet'))p.print=false;
        (s.plots??=[]).push(p);
        const blip=firstTag(firstTag(anchor,'Fallback'),'blip');
        if(blip)pictures.chartImage(links.get(relAttr(blip,'embed')));
      }catch{
        const fallback=firstTag(firstTag(anchor,'Fallback'),'pic');
        if(fallback)try{
          readPictureDrawing(anchor,fallback,links,s,pictures,warnings);
          warnings.add('charts opened as pictures');continue;
        }catch{}
        warnings.add('unsupported chart types or ranges');
      }
    }
  }
}

function writeChartSheet(ctx){
  const {s,i,xml}=ctx;
  const props=sheetTag(xml,'sheetPr'),prefs=printPreferences(s);
  if(s.tabColor)xmlChild(props,'tabColor',{rgb:'FF'+s.tabColor.slice(-6)});
  xmlChild(sheetTag(xml,'sheetViews'),'sheetView',{workbookViewId:0,zoomScale:s.zoom||null,tabSelected:book.index===i?1:0});
  if(s.protection){
    const pr=s.protection;
    sheetTag(xml,'sheetProtection',{...protectionXML(pr,protectionKeys,['objects']),content:(pr.content??pr.sheet)?1:0});
  }
  const margins=sheetTag(xml,'pageMargins',defaultMargins);
  const setup=sheetTag(xml,'pageSetup',{orientation:prefs.orientation,paperSize:prefs.paper==='Letter'?'1':'9'});
  writeExcelPage(s,xml,setup,margins,null);
}
function chartAnchor(ctx,drawing,p){
  const page=ctx.xml.documentElement.localName==='chartsheet';
  const anchor=drawNode(drawing.documentElement,page?'xdr:absoluteAnchor':'xdr:oneCellAnchor');
  if(page)drawNode(anchor,'xdr:pos',{x:0,y:0});
  else{
    const from=drawNode(anchor,'xdr:from');
    const fields={col:p.x,colOff:(p.dx??4)*emu,row:p.y,rowOff:(p.dy??4)*emu};
    for(const [name,value] of Object.entries(fields))drawNode(from,'xdr:'+name,{},value);
  }
  drawNode(anchor,'xdr:ext',{cx:p.width*emu,cy:p.height*emu});
  return anchor;
}
