"use strict";
const plotKinds=[
  ['column','Column'],['bar','Bar'],['line','Line'],['area','Area'],
  ['stack','Stacked column'],['scatter','Scatter'],['pie','Pie'],['doughnut','Doughnut'],...extraPlotKinds,...modernPlotKinds,...depthKinds
];
const palettes={
  Forecast:['#30242d','#cb153a','#df7b91','#df7b91','#9f4c37','#e7ac60','#6d637b','#a89a99'],
  Blood:['#da1937','#a4959b','#e58649','#8b60c7','#8a3544','#c88a99','#5a668c','#66626a'],
  Stable:['#128565','#d89339','#537fb9','#9159a6','#49a7a9','#d76a61','#526a64','#7dac53'],
  Marine:['#175889','#22a09d','#90cde2','#5957ae','#2d7dbd','#7fb98e','#c5a34a','#7a83aa'],
  Orchard:['#a33456','#e57742','#e0ab42','#5c9879','#5c587f','#b07787','#935348','#8d8116'],
  Graphite:['#263c47','#567079','#8b9da6','#c1cdcf','#465366','#9d8379','#878579','#bfae9e']
};
const defaultPlot={width:580,height:308,title:'',legend:true,labels:false,byRow:false,header:true,category:true,palette:'Blood',kind:'column'};
const isRoundPlot=kind=>kind==='pie'||kind==='pie3D'||kind==='doughnut';
function chartShape(p){
  if(p.pairs)return {points:Math.max(...p.pairs.map(g=>vectorLength(g.range))),series:p.pairs.length*(p.kind==='bubble'?2:1)};
  const across=p.r-p.l+1,down=p.d-p.t+1;
  return {points:(p.byRow?across:down)-Number(p.header),series:(p.fields?.length??(p.byRow?down:across))-labelDepth(p)};
}
function validChartShape(p){
  const {points,series}=chartShape(p);
  if(p.pairs)return points>0&&points<=4096&&series>0;
  return points>0&&series>0&&points<=4096&&series<=16&&points*series<=16384&&(!isRoundPlot(p.kind)||points<=100);
}
// Drawing names identify objects in Excel's Navigation and Selection
// panes. They are independent of visible titles and accessible descriptions.
function validDrawingIdentity(p){
  return (p.objectName==null||typeof p.objectName==='string'&&p.objectName.length<=255&&
    !!p.objectName.trim()&&!/[\x00-\x1f]/.test(p.objectName))&&(p.hidden==null||typeof p.hidden==='boolean');
}
function validatePlot(p){
  if(!p||!validDrawingIdentity(p)||!plotKinds.some(([k])=>k===p.kind)||!Object.hasOwn(palettes,p.palette)||
    !['byRow','category','header','legend','labels'].every(k=>typeof p[k]==='boolean')||
    typeof p.title!=='string'||p.title.length>250||p.print!=null&&typeof p.print!=='boolean'||
    p.sheet!=null&&(typeof p.sheet!=='string'||!p.sheet||p.sheet.length>31)||
    p.table!=null&&!validColumnName(p.table)||p.pivot!=null&&!validColumnName(p.pivot)||
    [p.dx,p.dy].some(n=>n!=null&&(!Number.isInteger(n)||Math.abs(n)>32768))||
    !['x','y','width','height','l','r','t','d'].every(k=>Number.isInteger(p[k])&&p[k]>=0)||
    p.width<280||p.width>2400||p.height<200||p.height>1600||
    p.x>=maxCols||p.y>=maxRows||p.l>p.r||p.t>p.d||p.r>=maxCols||p.d>=maxRows)
    throw Error('Invalid chart range or dimensions.');
  if(p.fields&&(!Array.isArray(p.fields)||p.fields.some(i=>!Number.isInteger(i)||i<0||i>(p.byRow?p.d-p.t:p.r-p.l))||new Set(p.fields).size!==p.fields.length))throw Error('Invalid chart series.');
  validateChartRanges(p);
  if(!validChartShape(p))throw Error(isRoundPlot(p.kind)?'Select a value series with 1–100 categories.':'Select 1–16 series, each with 1–4,096 data points and up to 16,384 values in total.');
  checkSeries(p);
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
  const {series,points}=chartShape(p),first=Number(p.header),label=labelDepth(p);
  if(p.pairs)return {points,groups:p.pairs};
  const at=(i,j)=>{
    const field=p.fields?.[j]??j;
    return p.byRow?[p.l+i,p.t+field]:[p.l+field,p.t+i];
  };
  const vector=j=>[...at(first,j),...at(first+points-1,j)];
  const bubble=p.kind==='bubble';
  const groups=seq(isRoundPlot(p.kind)&&p.kind!=='doughnut'?1:bubble?Math.floor(series/2):series).map(j=>{
    const k=(bubble?2:1)*j+label;
    return {header:p.header?at(0,k):null,range:vector(k),...(bubble?{sizeRange:vector(k+1)}:{})};
  });
  const category=p.labelRange??(p.category?vector(0):null);
  if(label>1)category.splice(2,2,...vector(label-1).slice(2));
  return {category,groups,points,at:(i,j)=>at(i+first,j)};
}
function plotData(s,p,all=false,hidden=null,calc=model,idx=book.sheets.indexOf(s)){
  const host=s;
  p=linkedPlot(s,p);
  if(p.sheet){
    s=chartSource(s,p);
    if(!s)throw Error('The source sheet for this chart is unavailable.');
    idx=book.sheets.indexOf(s);hidden=null;
  }
  const report=p.pivot&&s.pivotViews?.find(v=>v.name===p.pivot);
  const src=plotSources(p),colors=palettes[p.palette];
  const read=(x,y)=>calc.getFormattedCellValue(idx,y+1,x+1);
  const number=(x,y)=>{
    const cell=calc.getCell(idx,y+1,x+1);
    return cell?.type===1?+cell.text:null;
  };
  const title=(g,k)=>g.header&&read(...g.header)||g.name||p.seriesNames?.[k]||p.modern?.names?.[k]||(p.byRow?'Row '+(g.range[1]+1):'Column '+col(g.range[0]));
  const series=src.groups.map((g,k)=>({...g,name:title(g,k),color:p.seriesColors?.[k]||colors[k%colors.length],data:[],
    percent:decimalFormat(sheetCellStyle(s,...g.range)).includes('%'),...(g.sizeRange?{sizes:[]}:{})}));
  const categories=[],xData=[],indices=[],paths=[],levelCount=labelDepth(p);
  let parent=[];
  const label=pos=>renderedValue(read(...pos),number(...pos),sheetCellStyle(s,...pos));
  const visible=!all&&idx===book.index?gridState.y:null;
  const hiddenCols=!all&&(p.byRow||p.pairs)?new Set(hiddenAxis(s,'x')):null;
  const omitted=!all&&!visible&&!hidden?new Set([...(calc.hiddenRows?.[idx]||[]),...(calc.filteredRows?.[idx]||[])]):null;
  const rowHidden=y=>hidden?hidden(y):visible?.hidden(y)||omitted?.has(y);
  if(p.pairs)readSeriesPairs({series,categories,xData},all,
    ([x,y],range)=>range[1]===range[3]&&range[0]!==range[2]?hiddenCols?.has(x):rowHidden(y),label,number);
  else for(let i=0;i<src.points;i++){
    const pos=src.at(i,0);
    if(treePlot(p)||levelCount>1)parent=chartPath(seq(levelCount).map(j=>label(src.at(i,j))),parent);
    if(!p.byRow&&rowHidden(pos[1]))continue;
    if(report&&!p.byRow&&report.rowFields.length&&report.rows[pos[1]-report.first[1]]?.items.length!==report.rowFields.length)continue;
    if(hiddenCols?.has(pos[0]))continue;
    if(treePlot(p)||levelCount>1)paths.push(parent);
    const text=p.categoryLevels?parent.join(' / '):p.labelRange&&i<vectorLength(p.labelRange)?label(vectorAt(p.labelRange,i)):
      p.category&&!p.labelRange?label(pos):String(i+1);
    const x=xyPlot(p)&&p.category?number(...pos):i+1;
    if(!all&&xyPlot(p)&&x==null)continue;
    categories.push(text);xData.push(x);indices.push(i);
    for(const [k,g] of series.entries()){
      const offset=(g.sizes?2:1)*k+levelCount;
      g.data.push(number(...src.at(i,offset)));
      if(g.sizes)g.sizes.push(number(...src.at(i,offset+1)));
    }
  }
  const out={series,categories,xData,indices,colors,paths,...src,sourceSheet:s};
  if(p.labelRange&&all)out.labelCache=seq(vectorLength(p.labelRange)).map(i=>label(vectorAt(p.labelRange,i)));
  if(p.analysis)for(const [j,g] of series.entries())g.analysis=chartAnalysis(p,out,j,host);
  return out;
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
// A chart title or a picture description is independent of its name in
// the DrawingML layer. Avoid an ambiguous label when copying either one.
function worksheetDrawingNames(tab,except){
  const names=new Set();
  for(const key of ['plots','drawings','shapes','controls','slicers']){
    for(const [i,p] of (tab[key]||[]).entries())if(p!==except){
      const name=p.objectName||p.name||(key==='plots'?p.title||'Chart '+(i+1):
        key==='drawings'?p.alt||'Picture '+(i+1):p.caption);
      if(name)names.add(name.toLowerCase());
    }
  }
  return names;
}
function availableDrawingName(names,base){
  let name=base;
  for(let last=2;names.has(name.toLowerCase());last++){
    const suffix=' '+last;
    name=base.slice(0,255-suffix.length).replace(/[\uD800-\uDBFF]$/,'')+suffix;
  }
  names.add(name.toLowerCase());
  return name;
}
function copiedChart(tab,p){
  const name=p.objectName||p.title||'Chart',unique=availableDrawingName(worksheetDrawingNames(tab),name);
  if(name!==unique)p.objectName=unique;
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
function focusDrawingElement(el){
  // The grid temporarily hides an object covering its active cell. An
  // explicit jump transfers focus to the object, including at that cell.
  if(!el)return;
  el.classList.remove('cell-under');
  el.focus({preventScroll:true});
}
function focusPlot(index){
  if(current().chartSheet){focusGrid();return}
  const p=current().plots[index],g=gridState;
  if(!p)return;
  view.scrollLeft=Math.round(Math.max(0,(g.x.start(p.x)-g.x.leading-Math.max(4,(g.w-g.x.leading-p.width)/2))/g.x.ratio)*g.scale);
  view.scrollTop=Math.round(Math.max(0,(g.y.start(p.y)-g.y.leading-Math.max(4,(g.h-g.y.leading-p.height)/2))/g.y.ratio)*g.scale);
  showWindow();focusDrawingElement($('charts').querySelector('[data-plot="'+index+'"]'));
}
function addChart(kind){savePlot(proposeChart(rect(),kind))}
function removePlot(index){change(()=>current().plots.splice(index,1),true)}
function movePlot(index,patch){
  const p={...current().plots[index],...patch};validatePlot(p);
  change(()=>current().plots[index]=p,true);
  focusDrawingElement($('charts').querySelector('[data-plot="'+index+'"]'));
}
function manageCharts(){
  const ui=panel('Charts on '+current().name,'');
  for(const [i,p] of current().plots.entries()){
    const jump=action(p.objectName||p.title||plotKinds.find(([id])=>id===p.kind)[1]+' · '+selectionAddress(plotRange(p)),()=>{
      ui.dialog.close();
      if(current().hidePlots||p.hidden)change(()=>{current().hidePlots=false;delete p.hidden},true);
      focusPlot(i);
    },'grow');
    ui.content.append(group(jump,action('Edit',()=>{ui.dialog.close();chartDialog(i)},'outline')));
  }
  ui.open();
}
function chartDialog(index=-1,report=false){
  const edit=index>=0,original=edit?linkedPlot(current(),current().plots[index]):proposeChart();
  const choices=chartLinks();
  const preferred=choices.findIndex(c=>report?c.pivot&&pivotAt()?.name===c.pivot:
    c.tab===chartSource(current(),original)&&(c.table&&c.table===original.table||c.pivot&&c.pivot===original.pivot||
      !edit&&c.table&&tableAt()?.name===c.table&&String(rect())===String(c.range)));
  const linked=selectInput('Chart source',[[-1,'Cell range'],...choices.map((c,j)=>[j,c.label])],
    preferred<0&&report?choices.findIndex(c=>c.pivot):preferred);
  const ui=panel(edit?'Edit chart':'Insert chart',edit?'Save chart':'Insert chart',()=>savePlot(read(),index));
  ui.dialog.classList.add('chart-dialog');
  const type=selectInput('Chart type',plotKinds,original.kind),
    source=textInput('Data range',chartAddress(original)),
    title=textInput('Chart title',original.title),
    colors=selectInput('Color palette',Object.keys(palettes),original.palette),
    byRow=checkBox('Switch rows and columns',original.byRow),
    header=checkBox('Use headers',original.header),
    category=checkBox('Use category labels',original.category),
    levels=selectInput('Category levels',seq(8).map(i=>[i+1,String(i+1)]),original.categoryLevels||1),
    legend=checkBox('Legend',original.legend),labels=checkBox('Data labels',original.labels),
    printObject=checkBox('Print with sheet',original.print!==false);
  const levelField=labelled('Category levels',[levels]);
  const preview=element('div','plot-preview'),hint=element('p'),previewPane=element('aside','plot-pane');
  previewPane.append(preview,hint);
  const extra=plotOptions(original,update),stats=plotAnalysisOptions(original,update);
  const advanced=modernOptions(original,type,category,labels);
  const circles=roundOptions(original),perspective=viewOptions(original,labels);
  const pairs=pairOptions(original,{byRow,category,header,source},update,i=>{extra.drop(i);stats.drop(i)});
  title.maxLength=250;
  function read(){
    const selected=choices[+linked.value],area=selected?{i:book.sheets.indexOf(selected.tab),range:selected.range}:sourceArea(source.value);
    if(book.sheets[area.i].chartSheet)throw Error('Choose a range on a worksheet.');
    const [l,t,r,d]=area.range;
    const p={...original,l,t,r,d,title:title.value.trim(),palette:colors.value,kind:type.value,
      header:header.el.checked,category:category.el.checked,byRow:byRow.el.checked,legend:legend.el.checked,labels:labels.el.checked};
    delete p.sheet;delete p.pivot;delete p.table;
    if(printObject.el.checked)delete p.print;else p.print=false;
    if(area.i!==book.index)p.sheet=book.sheets[area.i].name;
    if(selected?.pivot)p.pivot=selected.pivot;
    if(selected?.table)p.table=selected.table;
    if(p.byRow!==original.byRow||p.category!==original.category||source.value!==chartAddress(original)){
      delete p.fields;delete p.labelRange;delete p.seriesNames;
    }
    if(xyPlot(p)||modernPlot(p))delete p.labelRange;
    levelField.hidden=!p.category||xyPlot(p)||modernPlot(p);
    if(!levelField.hidden&&+levels.value>1){
      p.categoryLevels=+levels.value;
      delete p.labelRange;
      if(p.categoryLevels!==original.categoryLevels){delete p.fields;delete p.seriesNames}
    }else{
      if(p.categoryLevels){delete p.fields;delete p.seriesNames}
      delete p.categoryLevels;
    }
    if(!edit&&p.sheet){p.x=a.x;p.y=a.y}
    else if(!edit&&source.value!==chartAddress(original)){
      const next=proposeChart([l,t,r,d],type.value);
      p.x=next.x;p.y=next.y;
    }
    pairs.read(p,selected);circles.read(p);perspective.read(p);advanced.read(p);extra.read(p);stats.read(p);validatePlot(p);return p;
  }
  function update(){
    preview.replaceChildren();ui.message.textContent='';
    try{
      const p=read(),data=plotData(current(),p);
      extra.show(p,data);stats.show(p,data);
      const count=data.series.reduce((sum,s)=>sum+s.data.filter(Number.isFinite).length,0);
      const note=modernPlot(p)?modernChartHint(p,data):'';
      preview.append(plotSVG(p,data,480,266));
      const side=p.byRow?'row':'column';
      hint.textContent=!count?'No numeric points in this selection.':note?note:p.kind==='doughnut'?data.series.length+' rings · one ring per '+side+', from inside to outside.':isRoundPlot(p.kind)?'Shows positive values from the first data '+side+'.':
        surfacePlot(p)?'Rows and columns form a grid. Color bands represent intervals of the measured values.':
        p.pairs?data.series.length+' series · '+data.categories.length+' observations across all series.':
        p.kind==='bubble'?'X, Y and size · '+data.categories.length+' observations.':
        p.kind==='stock'?'Use High, Low and Close, optionally preceded by Open.':
        data.series.length+' series · '+data.categories.length+' points each · one series per '+side+'.';
    }catch(err){ui.message.textContent=err.message;hint.textContent=''}
  }
  function choose(initial){
    const item=choices[+linked.value];
    source.disabled=!!item;
    byRow.el.disabled=header.el.disabled=category.el.disabled=!!item?.pivot;
    if(item){
      source.value=(item.tab===current()?'':quoteSheet(item.tab.name)+'!')+selectionAddress(item.range);
      if(!edit||!initial){
        byRow.el.checked=false;header.el.checked=item.header;category.el.checked=item.category;
      }
    }
    update();
  }
  if(choices.length)ui.content.append(labelled('Chart source',[linked]));
  linked.onchange=()=>choose(false);
  ui.content.append(group(labelled('Chart type',[type]),labelled('Data range',[source])),
    group(labelled('Title',[title]),labelled('Palette',[colors])),
    group(byRow.row,header.row,category.row),group(legend.row,labels.row,levelField),...(current().chartSheet?[]:[printObject.row]),pairs.panel,circles.panel,perspective.panel,advanced.panel,extra.panel,stats.box);
  ui.message.before(previewPane);
  if(original.fields)ui.content.append(element('p','','This chart uses selected '+(original.byRow?'rows':'columns')+'. Changing the range or orientation includes every series in the new range.'));
  if(edit)ui.footer.prepend(action('Remove',()=>{ui.dialog.close();removePlot(index)},'danger','Trash2'));
  ui.content.addEventListener('input',update);
  choose(true);ui.open(source.disabled?type:source);
}

function plotSVG(p,data,width=p.width,height=p.height){
  const ns='http://www.w3.org/2000/svg',svg=document.createElementNS(ns,'svg');
  const w=width,h=height,round=isRoundPlot(p.kind);
  const {categories:cats,series,colors,xData}=data;
  const projection=p.palette==='Forecast'&&p.kind==='line'&&series.length>=2;
  const interval=projection&&series.length===4&&series[2].name==='Lower'&&series[3].name==='Upper';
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
  if(modernPlot(p)){
    drawModernPlot(p,data,{w,h,top,el,tick,trim,fmt,hint,line,svg});
    return svg;
  }
  if(!round&&!surfacePlot(p)&&p.legend&&(series.length>1||p.title)){
    let x=18;
    for(const item of (interval?[...series.slice(0,2),{name:w<365?'Interval':'Confidence interval',color:'#f2bfca'}]:series)){
      const label=trim(item.name,22),len=label.length*6.6+29;
      if(x+len>w-15){x=18;top+=17}
      if(top>h*.37){tick(x,top+4,'…','start');break}
      el('rect',{x,y:top-5,width:10,height:10,rx:2,fill:item.color});
      hint(tick(x+15,top+4,label,'start'),item.name);
      x+=len;
    }
    top+=16;
  }
  for(const s of series)if(s.analysis?.caption&&top<h*.48){
    const text=s.analysis.caption;
    const t=tick(18,top+5,trim(text,Math.floor((w-36)/6.4)),'start',{class:'fit-caption',fill:s.color,'font-weight':600});
    hint(t,text);top+=17;
  }
  const empty=()=>tick(w/2,h/2,'No numeric data to plot');
  if(!n||!series.some(s=>s.data.some(Number.isFinite))){empty();return svg}
  if(depthKind(p.kind)){
    drawDepthPlot(p,data,{w,h,top,el,tick,trim,fmt,hint,line});
    return svg;
  }
  if(round){
    drawCircularChart(p,data,{w,h,top,el,tick,trim,fmt,hint});
    return svg;
  }
  drawPlotAxes(p,data,{w,h,top,el,tick,trim,fmt,hint,line,projection,interval});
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
    ['Go to data',()=>goTo(chartAddress(linkedPlot(current(),p))),'Table'],
    ['Move chart…',()=>sendChart(index),'ArrowRight'],
    current().chartSheet?['Show as worksheet',showChartGrid,'Sheet']:
      ['Duplicate chart',()=>savePlot(copiedChart(current(),{...p,x:Math.min(maxCols-6,p.x+1),y:Math.min(maxRows-14,p.y+2)})),'Copy'],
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
      change={x,y,...(p.dx!=null||p.dy!=null?{dx:4,dy:4}:{})};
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
  frame.setAttribute('aria-label',(p.objectName||p.title||'Chart '+(index+1))+' · '+selectionAddress(plotRange(p)));
  // Reflow the forecast graphic inside a phone viewport. Keep the saved
  // dimensions intact for printing, export and a larger window.
  const width=p.palette==='Forecast'&&p.x===0?Math.min(p.width,Math.max(258,gridState.w-gridState.left-12)):p.width;
  Object.assign(frame.style,{width:width+'px',height:p.height+'px'});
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
  frame.append(plotSVG(p,plotData(current(),p),width,p.height),grip,controls,handle);
  return frame;
}
function drawCharts(){
  const charts=$('charts'),s=current();charts.replaceChildren();
  if(s.chartSheet){showChartPage(s);return}
  $('chartStage')?.remove();
  if(s.charts&&!activeFilters().length){
    const pair=element('div','budget-charts');
    charts.append(pair);drawBudget(pair);
  }
  for(const [index,p] of (s.drawings||[]).entries())if(!p.hidden)charts.append(renderPicture(p,index));
  if(!s.hidePlots)for(const [index,p] of (s.plots||[]).entries()){
    if(!p.hidden)charts.append(renderPlot(p,index));
  }
  for(const [index,v] of (s.shapes||[]).entries())if(!v.hidden)charts.append(renderShape(v,index));
  for(const [index,v] of (s.slicers||[]).entries())charts.append(renderSlicer(v,index));
  const budget={remaining:50000};
  for(const [index,v] of (s.controls||[]).entries())charts.append(renderControl(v,index,false,budget));
  if(splitState)mirrorSplitObjects(charts);
}
function placeCharts(g=gridState,view=$('viewport'),layer=$('charts')){
  if(!layer.childElementCount)return;
  Object.assign(layer.style,{
    width:g.w+'px',height:g.h+'px',top:view.scrollTop/g.scale+'px',left:view.scrollLeft/g.scale+'px',
    clipPath:'inset('+g.top+'px 0 0 '+g.left+'px)'
  });
  for(const el of layer.children){
    if(el.hasAttribute('data-slicer')){placePicture(el,current().slicers?.[el.dataset.slicer],g,true);continue}
    if(el.hasAttribute('data-shape')){placePicture(el,current().shapes?.[el.dataset.shape],g);continue}
    if(el.hasAttribute('data-control')){placePicture(el,current().controls?.[el.dataset.control],g);continue}
    if(el.hasAttribute('data-drawing')){placePicture(el,current().drawings?.[el.dataset.drawing],g);continue}
    const p=current().plots?.[el.dataset.plot];
    const left=g.x.start(p?p.x:0)-g.x.scroll+(p?p.dx??4:8);
    const top=g.y.start(p?p.y:13)-g.y.scroll+(p?p.dy??4:-12);
    el.style.left=Math.round(left)+'px';el.style.top=Math.round(top)+'px';
    const fromTop=p&&p.y<g.y.fixed?g.top:g.y.leading,fromLeft=p&&p.x<g.x.fixed?g.left:g.x.leading;
    el.style.clipPath=top<fromTop||left<fromLeft?'inset('+Math.max(0,fromTop-top)+'px 0 0 '+Math.max(0,fromLeft-left)+'px)':'';
  }
  if(g===gridState)highlightCharts();
}
function highlightCharts(){
  const g=gridState,layer=$('charts');
  if(!g.x||!layer?.childElementCount)return;
  const editingCell=document.activeElement===grid||document.activeElement===edit||document.activeElement===bar;
  const x=g.x.screen(a.x)+Math.min(14,g.x.size(a.x)/2),y=g.y.screen(a.y)+g.y.size(a.y)/2;
  for(const el of layer.children){
    if(el.hasAttribute('data-drawing')||el.hasAttribute('data-slicer')||el.classList.contains('sheet-object'))continue;
    const covered=x>=el.offsetLeft&&x<el.offsetLeft+el.offsetWidth&&y>=el.offsetTop&&y<el.offsetTop+el.offsetHeight;
    el.classList.toggle('cell-under',editingCell&&covered);
  }
}
