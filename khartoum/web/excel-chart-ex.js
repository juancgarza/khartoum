"use strict";
// Excel's ChartEx parts store dimensions independently from series. The
// series joins a data record by id. Its formulas may be hidden _xlchart
// aliases or direct references, including references on another sheet.
function cxTitle(node){
  const tx=child(node,'tx');
  return (firstTag(tx,'v')?.textContent||descendants(tx,'t').map(t=>t.textContent).join('')).slice(0,250);
}
function cxColor(node){
  const fill=child(child(node,'spPr'),'solidFill'),hex=attr(child(fill,'srgbClr'),'val');
  return /^[a-f\d]{6}$/i.test(hex)?'#'+hex.toLowerCase():null;
}
function readExtendedChart(doc,anchor,s,names){
  const root=doc.documentElement,chart=child(root,'chart'),area=child(chart,'plotArea');
  const dst=child(area,'plotAreaRegion'),entries=childrenNamed(dst,'series');
  const type=attr(entries[0],'layoutId'),pareto=entries.some(n=>attr(n,'layoutId')==='paretoLine');
  const kind=type==='clusteredColumn'?(pareto?'pareto':'histogram'):type;
  const bad=()=>{throw Error('Unsupported ChartEx data or chart type.')};
  if(root.namespaceURI!==drawNS.cx||!modernPlot({kind})||!entries.length||entries.length>17)bad();
  const datasets=new Map(childrenNamed(child(root,'chartData'),'data').map(n=>[attr(n,'id'),n]));
  const refs=new Map();
  const source=node=>{
    const f=child(node,'f')?.textContent?.trim();
    if(!f)return null;
    const resolved=names?.get(f.toUpperCase())||f;
    return chartRangeText(resolved,s,refs);
  };
  const series=[];
  for(const entry of entries){
    if(attr(entry,'layoutId')==='paretoLine')continue;
    if(attr(entry,'layoutId')!==type)bad();
    const data=datasets.get(attr(child(entry,'dataId'),'val'));
    if(!data)bad();
    const dim=key=>Array.from(data.children).find(el=>attr(el,'type')===key);
    const value=source(dim('val')||dim('size')),category=source(dim('cat'));
    if(!value)bad();
    const title=source(child(child(entry,'tx'),'txData'));
    series.push({value,category,title,caption:cxTitle(entry),color:cxColor(entry)});
  }
  if(!series.length||refs.size!==1)bad();
  const first=series[0],v=first.value;
  const byRow=v[0]!==v[2]||v[1]===v[3]&&(first.title?.[0]===v[0]-1||series[1]?.value[0]===v[0]);
  const primary=byRow?0:1,field=1-primary;
  const header=series.every(({title,value})=>title&&title[primary]===value[primary]-1&&title[field]===value[field]);
  const aligned=r=>r[primary]===v[primary]&&r[primary+2]===v[primary+2];
  if(series.some(({value,category})=>value[field]!==value[field+2]||!aligned(value)||String(category)!==String(first.category)))bad();
  const category=!!first.category,fields=[];
  if(category){
    const c=first.category;
    if(!aligned(c)||c[field+2]-c[field]>7||!treePlot({kind})&&c[field+2]!==c[field])bad();
    for(let k=c[field];k<=c[field+2];k++)fields.push(k);
  }
  for(const item of series)fields.push(item.value[field]);
  if(new Set(fields).size!==fields.length)bad();
  const min=Math.min(...fields),max=Math.max(...fields);
  const start=v[primary]-Number(header),end=v[primary+2];
  const [l,t,r,d]=byRow?[start,min,end,max]:[min,start,max,end];
  const lead=entries[0],dataLabels=child(lead,'dataLabels'),show=child(dataLabels,'visibility');
  const props=child(lead,'layoutPr'),vis=child(props,'visibility'),axes=childrenNamed(area,'axis');
  const flagOr=(node,k,def)=>node?.hasAttribute(k)?flag(node,k):def;
  const palette=Object.keys(palettes).find(key=>palettes[key][0].toLowerCase()===first.color)||'Blood';
  const m={},p={...defaultPlot,...readChartPosition(anchor,s),kind,l,t,r,d,byRow,header,category,palette,
    title:cxTitle(child(chart,'title')),legend:!!child(chart,'legend'),labels:!!dataLabels,modern:m};
  if(fields.some((f,i)=>f!==min+i))p.fields=fields.map(f=>f-min);
  const name=refs.values().next().value;
  if(sliceKey(name)!==sliceKey(s.name))p.sheet=name;
  if(!header&&series.some(row=>row.caption))m.names=series.map(row=>row.caption);
  if(series.some((row,i)=>row.color&&row.color!==palettes[palette][i%palettes[palette].length].toLowerCase()))
    p.seriesColors=series.map(row=>row.color);
  for(const point of childrenNamed(lead,'dataPt')){
    const color=cxColor(point),idx=+attr(point,'idx');
    if(color&&Number.isInteger(idx)&&idx>=0&&idx<4096)(m.colors??=[])[idx]=color;
  }
  for(const axis of axes){
    const cat=child(axis,'catScaling'),title=cxTitle(child(axis,'title')).slice(0,160);
    if(title)p[cat?'xTitle':'yTitle']=title;
    const gap=attr(cat,'gapWidth');
    if(gap&&Number.isFinite(+gap))m.gap=+gap;
  }
  if(binPlot(p)){
    const bins=child(props,'binning'),width=child(bins,'binSize'),count=child(bins,'binCount');
    m.mode=child(props,'aggregation')?'category':width?'width':count?'count':'auto';
    // Some Office writers use a val attribute. MS-ODRAWXML and the
    // Microsoft SDK define the contents as a double or unsigned integer.
    if(width)m.width=Number(attr(width,'val')||width.textContent);
    if(count)m.count=Number(attr(count,'val')||count.textContent);
    if(bins){
      m.closed=attr(bins,'intervalClosed')||'r';
      for(const key of ['overflow','underflow'])if(bins.hasAttribute(key)&&Number.isFinite(+attr(bins,key)))m[key]=+attr(bins,key);
    }
  }else if(kind==='waterfall'){
    m.connectors=flagOr(vis,'connectorLines',true);
    m.totals=childrenNamed(child(props,'subtotals'),'idx').map(el=>+attr(el,'val'));
  }else if(kind==='boxWhisker'){
    m.quartile=attr(child(props,'statistics'),'quartileMethod')||'exclusive';
    m.meanLine=flagOr(vis,'meanLine',false);m.meanMarker=flagOr(vis,'meanMarker',true);
    m.inner=flagOr(vis,'nonoutliers',false);m.outliers=flagOr(vis,'outliers',true);
  }else if(treePlot(p)){
    m.parent=attr(child(props,'parentLabelLayout'),'val')||'banner';
    m.labelCategory=flagOr(show,'categoryName',true);m.labelValue=flagOr(show,'value',false);
  }
  validatePlot(p);
  return p;
}
