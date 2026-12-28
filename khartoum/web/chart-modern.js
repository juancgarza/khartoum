"use strict";
const modernPlotKinds=[
  ['waterfall','Waterfall'],['histogram','Histogram'],['pareto','Pareto'],['boxWhisker','Box and whisker'],
  ['funnel','Funnel'],['treemap','Treemap'],['sunburst','Sunburst']
];
const modernPlot=p=>modernPlotKinds.some(([k])=>k===p.kind);
const binPlot=p=>p.kind==='histogram'||p.kind==='pareto';
const treePlot=p=>p.kind==='treemap'||p.kind==='sunburst';
const labelDepth=p=>p.category?(treePlot(p)?(p.fields?.length??(p.byRow?p.d-p.t+1:p.r-p.l+1))-1:p.categoryLevels||1):0;
function checkModernPlot(p){
  if(!modernPlot(p)){
    if(p.modern!=null)throw Error('Remove the extra chart settings.');
    return;
  }
  const {series,points}=chartShape(p),m=p.modern??{};
  if(treePlot(p)&&(!p.category||labelDepth(p)<1||labelDepth(p)>8))
    throw Error('Select one to eight levels of labels followed by one size column.');
  if(series!==1&&p.kind!=='boxWhisker')throw Error('Use one numeric series and optional category labels.');
  const invalid=()=>{throw Error('Invalid chart settings.')};
  if(!m||Array.isArray(m)||typeof m!=='object')invalid();
  for(const key of ['connectors','meanLine','meanMarker','inner','outliers','vary','labelCategory','labelValue'])
    if(m[key]!=null&&typeof m[key]!=='boolean')invalid();
  if(m.gap!=null&&(!Number.isFinite(m.gap)||m.gap<0||m.gap>5))throw Error('Gap width must be between 0 and 500%.');
  if(m.totals!=null&&(!Array.isArray(m.totals)||new Set(m.totals).size!==m.totals.length||
    m.totals.some(i=>!Number.isInteger(i)||i<0||i>=points)))throw Error('Choose total positions from 1 to '+points+'.');
  if(!['inclusive','exclusive'].includes(m.quartile??'exclusive')||
    !['none','banner','overlapping'].includes(m.parent??'banner')||
    !['r','l'].includes(m.closed??'r'))invalid();
  if(m.names&&(!Array.isArray(m.names)||m.names.length>16||m.names.some(v=>typeof v!=='string'||v.length>512)))invalid();
  if(m.colors&&(!Array.isArray(m.colors)||m.colors.length>4096||m.colors.some(v=>v!=null&&!/^#[0-9a-f]{6}$/i.test(v))))invalid();
  if(binPlot(p)){
    if(!['auto','category','width','count'].includes(m.mode??'auto'))invalid();
    if(m.mode==='category'&&!p.category)throw Error('Select a label column followed by values to sum by category.');
    if(m.mode==='width'&&!(Number.isFinite(m.width)&&m.width>0))throw Error('Enter a positive bin width.');
    for(const key of ['underflow','overflow'])if(m[key]!=null&&!Number.isFinite(m[key]))throw Error('Enter a number for each bin limit.');
    if(m.underflow!=null&&m.overflow!=null&&m.underflow>=m.overflow)
      throw Error('Set the underflow below the overflow.');
    const minimum=1+Number(m.underflow!=null)+Number(m.overflow!=null);
    if(m.mode==='count'&&(!Number.isInteger(m.count)||m.count<minimum||m.count>512))
      throw Error('Choose '+minimum+' to 512 bins, including the outer bins.');
  }
}
function modernChartHint(p,data){
  if(treePlot(p))return labelDepth(p)+' label level'+(labelDepth(p)===1?'':'s')+' · positive values in the last '+(p.byRow?'row':'column')+' set the areas.';
  if(binPlot(p)){
    const bins=chartBins(p,data);
    const groups=bins.length+' '+(p.modern?.mode==='category'?'categories':'bins');
    return groups+(p.kind==='pareto'?' · descending totals with cumulative percentage.':' · '+data.series[0].data.filter(Number.isFinite).length+' observations.');
  }
  if(p.kind==='waterfall')return 'Type the positions of totals, counting from 1 after the header. Other values add to the running balance.';
  if(p.kind==='boxWhisker')return 'Boxes span the middle 50%. Whiskers extend to data within 1.5 times the interquartile range.';
  return 'Stages follow worksheet order. Bar width is proportional to the positive values.';
}
function drawModernPlot(p,data,f){
  try{
    if(treePlot(p))drawChartTree(p,data,f);
    else if(p.kind==='boxWhisker')drawBoxPlot(p,data,f);
    else if(p.kind==='funnel')drawFunnel(p,data,f);
    else drawModernBars(p,data,f);
  }catch(e){
    if(e.name!=='RangeError')throw e;
    f.tick(f.w/2,f.h/2,f.trim(e.message,Math.floor(f.w/6)-2));
  }
}

function shiftChartPoints(p,range,shift){
  const options=p.modern,axis=p.byRow?0:1;
  const old=(p.byRow?p.l:p.t)+Number(p.header);
  const first=range[axis]+Number(p.header),last=range[axis+2];
  const index=i=>{
    const next=shift(old+i);
    return next==null||next<first||next>last?null:next-first;
  };
  if(p.kind==='waterfall'&&options.totals)options.totals=options.totals.map(index).filter(i=>i!=null);
  if((p.kind==='waterfall'||p.kind==='funnel')&&options.colors){
    const colors=[];
    for(const [i,color] of options.colors.entries()){
      const j=index(i);if(j!=null&&color)colors[j]=color;
    }
    options.colors=Array.from(colors,c=>c||null);
  }
}
