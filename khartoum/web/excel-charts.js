"use strict";
// DrawingML charts remain linked to worksheet ranges. Use DOM textContent
// for cached titles, labels and sheet names even when they contain XML markup.
const drawNS={
  xdr:'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
  a:'http://schemas.openxmlformats.org/drawingml/2006/main',
  c:'http://schemas.openxmlformats.org/drawingml/2006/chart'
};
const emu=9525;
function drawNode(parent,name,attrs={},text){
  const node=parent.ownerDocument.createElementNS(drawNS[name.split(':')[0]],name);
  for(const [key,value] of Object.entries(attrs)){
    if(value==null)continue;
    if(key==='r:id')node.setAttributeNS(nsRel,key,value);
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
function writeChartAxis(plot,id,cross,pos,numeric,primary){
  const axis=chartTag(plot,numeric?'valAx':'catAx');
  chartTag(axis,'axId',id);
  chartTag(chartTag(axis,'scaling'),'orientation','minMax');
  chartTag(axis,'delete',0);chartTag(axis,'axPos',pos);
  if(!primary)chartTag(axis,'majorGridlines');
  if(numeric)drawNode(axis,'c:numFmt',{formatCode:'General',sourceLinked:1});
  chartTag(axis,'majorTickMark','none');chartTag(axis,'minorTickMark','none');
  chartTag(axis,'tickLblPos','low');chartTag(axis,'crossAx',cross);chartTag(axis,'crosses','autoZero');
  if(!numeric){
    chartTag(axis,'auto',1);chartTag(axis,'lblAlgn','ctr');chartTag(axis,'lblOffset',100);
  }else if(!primary)chartTag(axis,'crossBetween','between');
}
function excelChartPart(s,p){
  const data=plotData(s,p,true),doc=newDocument('c:chartSpace',drawNS.c),root=doc.documentElement;
  const kind=p.kind,round=isRoundPlot(kind),scatter=kind==='scatter',bar=kind==='bar';
  chartTag(root,'lang','en-US');chartTag(root,'roundedCorners',0);
  const chart=chartTag(root,'chart');
  if(p.title)writeChartTitle(chart,p.title);
  chartTag(chart,'autoTitleDeleted',p.title?0:1);
  const area=chartTag(chart,'plotArea');chartTag(area,'layout');
  const chartType=({column:'bar',stack:'bar'})[kind]||kind;
  const plot=chartTag(area,chartType+'Chart');
  if(chartType==='bar'){
    chartTag(plot,'barDir',bar?'bar':'col');chartTag(plot,'grouping',kind==='stack'?'stacked':'clustered');
  }else if(scatter)chartTag(plot,'scatterStyle','marker');
  else if(!round)chartTag(plot,'grouping','standard');
  chartTag(plot,'varyColors',round?1:0);
  data.series.forEach((g,k)=>{
    const ser=chartTag(plot,'ser');
    chartTag(ser,'idx',k);chartTag(ser,'order',k);
    const tx=chartTag(ser,'tx');
    if(g.header)chartCache(tx,s,g.header,[g.name],false);
    else drawNode(tx,'c:v',{},g.name);
    if(scatter)drawNode(drawNode(chartTag(ser,'spPr'),'a:ln'),'a:noFill');
    else if(!round)writeSeriesColor(ser,g.color,kind==='line');
    if(kind==='line'||scatter){
      const marker=chartTag(ser,'marker');
      chartTag(marker,'symbol','circle');chartTag(marker,'size',5);
      writeSeriesColor(marker,g.color);
    }
    if(round)g.data.forEach((_,idx)=>{
      const pt=chartTag(ser,'dPt');chartTag(pt,'idx',idx);writeSeriesColor(pt,data.colors[idx%data.colors.length]);
    });
    const labels=chartTag(ser,scatter?'xVal':'cat');
    chartCache(labels,s,data.category,scatter?data.xData:data.categories,scatter);
    chartCache(chartTag(ser,scatter?'yVal':'val'),s,g.range,g.data,true);
    if(kind==='line'||scatter)chartTag(ser,'smooth',0);
  });
  if(p.labels){
    const labels=chartTag(plot,'dLbls');
    chartTag(labels,'showLegendKey',0);chartTag(labels,'showVal',round?0:1);
    chartTag(labels,'showCatName',0);chartTag(labels,'showSerName',0);chartTag(labels,'showPercent',round?1:0);
  }
  if(kind==='stack')chartTag(plot,'overlap',100);
  if(kind==='doughnut')chartTag(plot,'holeSize',65);
  if(!round){
    chartTag(plot,'axId',101);chartTag(plot,'axId',102);
    writeChartAxis(area,101,102,bar?'l':'b',scatter,true);
    writeChartAxis(area,102,101,bar?'b':'l',true,false);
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
function writeExcelCharts(ctx){
  const {s,i,xml,files,types}=ctx;
  const plots=[...(s.charts?budgetPlotDefinitions():[]),...(s.plots||[])];
  if(!plots.length)return;
  const path='xl/drawings/drawing'+(i+1)+'.xml',doc=newDocument('xdr:wsDr',drawNS.xdr);
  const relations=newDocument('Relationships',nsPackage);
  sheetTag(xml,'drawing',{'r:id':addRelationship(ctx,'drawing','../'+path.slice(3))});
  contentType(types,path,'drawing');
  plots.forEach((p,j)=>{
    const id=1+i*100+j,part='xl/charts/chart'+id+'.xml',rId=addRelationship({rels:relations},'chart','../'+part.slice(3));
    contentType(types,part,'drawingml.chart');
    savePart(files,part,excelChartPart(s,p));
    const anchor=drawNode(doc.documentElement,'xdr:oneCellAnchor'),from=drawNode(anchor,'xdr:from');
    const fields={col:p.x,colOff:4*emu,row:p.y,rowOff:4*emu};
    for(const [name,value] of Object.entries(fields))drawNode(from,'xdr:'+name,{},value);
    drawNode(anchor,'xdr:ext',{cx:p.width*emu,cy:p.height*emu});
    const frame=drawNode(anchor,'xdr:graphicFrame',{macro:''}),props=drawNode(frame,'xdr:nvGraphicFramePr');
    drawNode(props,'xdr:cNvPr',{id,name:'Chart '+id,descr:p.title||undefined});
    drawNode(props,'xdr:cNvGraphicFramePr');
    const transform=drawNode(frame,'xdr:xfrm');
    drawNode(transform,'a:off',{x:0,y:0});drawNode(transform,'a:ext',{cx:0,cy:0});
    const graphic=drawNode(frame,'a:graphic'),data=drawNode(graphic,'a:graphicData',{uri:drawNS.c});
    drawNode(data,'c:chart',{'r:id':rId});
    drawNode(anchor,'xdr:clientData');
  });
  savePart(files,path,doc);savePart(files,relFile(path),relations);
}

function localChartRange(node,s){
  const formula=firstTag(node,'f')?.textContent;
  if(!formula)return null;
  const at=formula.lastIndexOf('!');
  if(at>=0){
    const sheetName=formula.slice(0,at).replace(/^'|'$/g,'').replaceAll("''","'");
    if(sheetName.toLowerCase()!==s.name.toLowerCase())throw Error('Cross-sheet chart reference');
  }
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
  const w=ext?+attr(ext,'cx')/emu:pixels('col',s.widths,100),h=ext?+attr(ext,'cy')/emu:pixels('row',s.heights,25);
  return {x,y,width:Math.max(280,Math.min(2400,Math.round(w)||580)),height:Math.max(200,Math.min(1600,Math.round(h)||308))};
}
function readExcelPlot(xml,anchor,s){
  const chart=firstTag(xml,'chart'),area=child(chart,'plotArea');
  const plots=Array.from(area.children).filter(el=>el.localName.endsWith('Chart'));
  if(plots.length!==1)throw Error('Multiple overlaid series groups');
  const plot=plots[0],group=attr(child(plot,'grouping'),'val');
  let kind=plot.localName.replace('Chart','');
  if(kind==='bar'){
    if(attr(child(plot,'barDir'),'val')==='col')kind=group==='stacked'?'stack':'column';
    if(group==='percentStacked'||kind==='bar'&&group==='stacked')throw Error('Unrecognized stacking mode');
  }else if(group==='stacked'||group==='percentStacked')throw Error('Unrecognized stacking mode');
  const data=childrenNamed(plot,'ser');
  const series=data.map(ser=>({
    value:localChartRange(child(ser,kind==='scatter'?'yVal':'val'),s),
    labels:localChartRange(child(ser,kind==='scatter'?'xVal':'cat'),s),
    title:localChartRange(child(ser,'tx'),s)
  }));
  if(!series.length||series.some(src=>!src.value))throw Error('Missing series reference');
  const start=series[0],v=start.value;
  const byRow=v[0]!==v[2]||v[1]===v[3]&&(start.title?.[0]===v[0]-1||series.length>1&&series[1].value[0]===v[0]);
  const valueDim=byRow?0:1,fieldDim=1-valueDim;
  let header=series.every(({value,title})=>title&&title[valueDim]===value[valueDim]-1&&title[fieldDim]===value[fieldDim]);
  const category=!!start.labels;
  if(series.some(src=>String(src.labels)!==String(start.labels)))throw Error('Different series labels');
  const ranges=[...(category?[start.labels]:[]),...series.map(item=>item.value)];
  if(ranges.some(range=>range[fieldDim]!==range[fieldDim+2]||range[valueDim]!==v[valueDim]||range[valueDim+2]!==v[valueDim+2]))throw Error('Unaligned chart references');
  const primary=v[valueDim]-Number(header),last=v[valueDim+2],fields=ranges.map(r=>r[fieldDim]);
  const min=Math.min(...fields),max=Math.max(...fields);
  const [l,t,r,d]=byRow?[primary,min,last,max]:[min,primary,max,last];
  const title=descendants(child(chart,'title'),'t').map(node=>node.textContent).join('').slice(0,250);
  const labels=flag(child(child(plot,'dLbls'),'showVal'),'val')||flag(child(child(plot,'dLbls'),'showPercent'),'val');
  const color=attr(firstTag(data[0],'srgbClr'),'val').toLowerCase();
  const palette=Object.keys(palettes).find(key=>palettes[key][0]==='#'+color)||'Stable';
  const p={...defaultPlot,l,t,r,d,kind,byRow,header,category,title,legend:!!child(chart,'legend'),labels,palette,...readChartPosition(anchor,s)};
  if(fields.some((x,i)=>x-min!==i))p.fields=fields.map(x=>x-min);
  validatePlot(p);
  return p;
}
function readExcelCharts(files,xml,rels,s,warnings){
  for(const drawing of descendants(xml,'drawing')){
    const rel=rels.get(drawing.getAttributeNS(nsRel,'id'));
    if(!rel||rel.type!=='drawing'||rel.external){warnings.add('unsupported drawings');continue}
    const path=rel.target,doc=xmlPart(files,path,false);
    if(!doc){warnings.add('missing drawings');continue}
    const links=relationships(files,path);
    for(const anchor of doc.documentElement.children){
      const ch=firstTag(anchor,'chart');
      const rel=ch&&links.get(ch.getAttributeNS(nsRel,'id'));
      if(!rel||rel.type!=='chart'||rel.external){warnings.add('shapes or images');continue}
      if((s.plots?.length||0)>=64){warnings.add('extra charts');continue}
      try{
        const p=readExcelPlot(xmlPart(files,rel.target),anchor,s);
        (s.plots??=[]).push(p);
      }catch{warnings.add('unsupported chart types or ranges')}
    }
  }
}
