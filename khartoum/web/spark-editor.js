"use strict";
function sparkArea(range,sourceSheet,index=book.index){
  const address=selectionAddress(range);
  return sourceSheet===book.sheets[index].name?address:quoteSheet(sourceSheet)+'!'+address;
}
function sparkSeries(source,location,byColumn){
  const {i,range}=sourceArea(source),[l,t,r,d]=range;
  safeArea(...range,sparkPointLimit);
  const n=byColumn?r-l+1:d-t+1;
  const [x,y,x2,y2]=rangeOf(location);
  if(x!==x2&&y!==y2||Math.max(x2-x,y2-y)+1!==n&&!(x===x2&&y===y2))
    throw Error('Choose a single starting cell or '+n+' destinations in one row or column.');
  const across=x!==x2||y===y2&&byColumn;
  safeArea(x,y,x+(across?n-1:0),y+(across?0:n-1),sparkPointLimit);
  const sheet=book.sheets[i].name;
  return seq(n).map(j=>{
    const destX=across?x+j:x,destY=across?y:y+j;
    const data=byColumn?[l+j,t,l+j,d]:[l,t+j,r,t+j];
    return {address:ref(destX,destY),data:quoteSheet(sheet)+'!'+selectionAddress(data)};
  });
}
function sparkFields(group){
  if(!group){
    const [l,t,r,d]=rect();
    if(l===r&&t===d&&!raw(l,t))return {source:'',location:ref(l,t),byColumn:false};
    const byColumn=l===r&&t!==d;
    return {source:selectionAddress(),location:byColumn?ref(l,d+1):ref(r+1,t),byColumn};
  }
  // Most groups are a contiguous rectangle. Excel also permits unrelated
  // ranges in one group. Keep these intact when changing presentation.
  const parts=group.series.map(item=>sparkSource(item.data,current().name));
  const first=parts[0],byColumn=first.range[0]===first.range[2]&&first.range[1]!==first.range[3];
  function bounds(boxes){
    return boxes.reduce(([l,t,r,d],[x,y,xx,yy])=>[Math.min(l,x),Math.min(t,y),Math.max(r,xx),Math.max(d,yy)]);
  }
  const locations=group.series.map(item=>position(item.address)).map(([x,y])=>[x,y,x,y]);
  const source=sparkArea(bounds(parts.map(p=>p.range)),first.sheet),location=selectionAddress(bounds(locations));
  const custom={source:'',location:'',byColumn,custom:true};
  if(parts.some(part=>part.sheet!==first.sheet))return custom;
  try{
    const series=sparkSeries(source,location,byColumn),lookup=new Map(group.series.map(item=>[item.address,item.data]));
    if(series.length!==group.series.length||series.some(item=>
      sparkSource(lookup.get(item.address),current().name).range.join()!==sparkSource(item.data,current().name).range.join()))return custom;
    return {source,location,byColumn};
  }catch{return custom}
}
function sparkEdit(group,prior){
  const s=current();
  const conflicts=new Set(group.series.map(item=>item.address));
  if(s.sparklines?.some(g=>g!==prior&&g.series.some(item=>conflicts.has(item.address))))
    throw Error('Choose a location outside existing sparklines.');
  change(()=>{
    newSparkGroups(s,[group],prior);
    clearBounds(s);
  },true);
  const first=position(group.series[0].address),end=position(group.series.at(-1).address);
  selectRect([...first,...end],true);
}
function regroupSparks(range,split){
  const s=current(),subset=[],settings=sparkAt()?.group;
  for(const g of s.sparklines||[])for(const item of g.series){
    if(inRect(...position(item.address),range))subset.push({g,item});
  }
  if(subset.length<2&&!split)throw Error('Select at least two sparklines to group them.');
  const next=split?subset.map(({g,item})=>({...g,series:[item]})):
    [{...(settings||subset[0].g),series:subset.map(({item})=>item)}];
  change(()=>newSparkGroups(s,next),true);
}
function sparkCommands(){
  const active=sparkAt(),range=rect();
  const selected=current().sparklines?.some(g=>g.series.some(item=>inRect(...position(item.address),range)));
  const commands=[[active?'Edit sparklines…':'Sparklines…',sparkDialog,'ChartLine']];
  if(!selected)return commands;
  if(range[2]!==range[0]||range[3]!==range[1])commands.push(['Group sparklines',()=>regroupSparks(range,false),'ChartLine']);
  if(active?.group.series.length>1)commands.push(['Ungroup sparklines',()=>regroupSparks(range,true),'ChartLine']);
  commands.push(['Clear selected sparklines',()=>clearSparks(range),'Trash2']);
  return commands;
}
function sparkDialog(){
  const prior=sparkAt()?.group,g=prior||sparkGroup({negative:true,last:true});
  const init=sparkFields(prior);
  const source=textInput('Sparkline data',init.source),location=textInput('Sparkline location',init.location);
  source.placeholder='B2:G6';location.placeholder='H2:H6';
  const direction=selectInput('Series by',[['rows','Rows'],['cols','Columns']],init.byColumn?'cols':'rows');
  const kind=selectInput('Sparkline type',sparkTypes,g.kind),weight=textInput('Line weight',g.weight,'number');
  weight.min='0';weight.max='1584';weight.step='any';
  const blanks=selectInput('Empty cells',[['gap','Gaps'],['zero','Zero'],['span','Connect']],g.blanks);
  const dates=textInput('Date axis',g.dates);
  dates.placeholder='Optional, e.g. B1:G1';
  const scaleOptions=[['individual','Individual'],['group','Same for group'],['custom','Custom']];
  const min=selectInput('Minimum',scaleOptions,g.minAxisType),max=selectInput('Maximum',scaleOptions,g.maxAxisType);
  const lo=textInput('Minimum value',g.manualMin,'number'),hi=textInput('Maximum value',g.manualMax,'number');
  lo.step=hi.step='any';
  const colors={},flags={},pointOptions=element('div','spark-options');
  function color(key,label){
    const picker=textInput(label+' color',g.colors[key],'color');
    colors[key]=picker;return picker;
  }
  function flag(key,label){
    const box=checkBox(label,g[key]);
    flags[key]=box.el;return box.row;
  }
  for(const [k,label] of [['markers','Markers'],['negative','Negative'],['high','High point'],['low','Low point'],
    ['first','First point'],['last','Last point']])pointOptions.append(group(flag(k,label),color(k,label)));
  const preview=element('div','spark-preview'),summary=element('small','spark-caption');
  preview.setAttribute('aria-live','polite');
  function read(){
    const byColumn=direction.value==='cols';
    const same=prior&&init.source===source.value&&init.location===location.value&&init.byColumn===byColumn;
    const series=same?prior.series:sparkSeries(source.value,location.value,byColumn);
    const candidate={kind:kind.value,weight:weight.valueAsNumber,blanks:blanks.value,series,colors:{},
      minAxisType:min.value,maxAxisType:max.value};
    for(const [k,el] of Object.entries(flags))if(el.checked)candidate[k]=true;
    for(const [k,el] of Object.entries(colors))candidate.colors[k]=el.value;
    if(dates.value.trim()){
      const {i,range}=sourceArea(dates.value);
      candidate.dates=quoteSheet(book.sheets[i].name)+'!'+selectionAddress(range);
    }
    if(min.value==='custom')candidate.manualMin=lo.valueAsNumber;
    if(max.value==='custom')candidate.manualMax=hi.valueAsNumber;
    checkSparkGroup(candidate,current().name);
    return candidate;
  }
  const p=panel(prior?'Edit sparklines':'Create sparklines',prior?'Update group':'Insert',()=>{
    sparkEdit(read(),prior);
  });
  const axes=element('details','spark-details');
  const scale=group(labelled('Minimum',[min,lo]),labelled('Maximum',[max,hi]));
  const axis=group(group(flag('displayXAxis','Show axis'),color('axis','Axis')),
    flag('displayHidden','Hidden data'),flag('rightToLeft','Right to left'));
  axes.append(element('summary','','Axis, dates and empty cells'),scale,
    group(labelled('Date axis',[dates]),labelled('Empty cells',[blanks])),axis);
  const appearance=group(labelled('Type',[kind]),labelled('Series by',[direction]),
    labelled('Weight (pt)',[weight]),labelled('Color',[color('series','Series')]));
  const controls=group(labelled('Data range',[source]),labelled('Location',[location]));
  p.dialog.classList.add('spark-panel');
  if(init.custom){
    source.disabled=location.disabled=direction.disabled=true;
    source.value='Multiple ranges';location.value=prior.series.length+' cells';
    init.source=source.value;init.location=location.value;
    p.content.append(element('small','','This group uses separate ranges. Ungroup to move one sparkline or change its source.'));
  }
  p.content.append(controls,appearance,preview,summary,pointOptions,axes);
  if(prior)p.footer.prepend(action('Clear group',()=>{clearSparks([a.x,a.y,a.x,a.y],true);p.dialog.close()},'outline'));
  function draw(){
    preview.replaceChildren();summary.textContent='';p.message.textContent='';
    const line=kind.value==='line';
    weight.disabled=flags.markers.disabled=colors.markers.disabled=!line;
    lo.hidden=min.value!=='custom';hi.hidden=max.value!=='custom';
    lo.disabled=lo.hidden;hi.disabled=hi.hidden;
    scale.hidden=kind.value==='stacked';
    if(!source.value.trim()||!location.value.trim()){summary.textContent='Choose a data range and a starting cell.';p.ok.disabled=true;return}
    try{
      const next=read();
      const series=next.series;
      for(const item of series.slice(0,3)){
        const sample=element('div');sample.append(element('small','',item.address),sparkSVG(next,item,175,45));preview.append(sample);
      }
      summary.textContent=series.length+' sparkline'+(series.length===1?'':'s')+(series.length>3?' · First 3 shown':'')+
        ' · Existing cell values are kept.';
      p.ok.disabled=false;
    }catch(e){p.message.textContent=e.message;p.ok.disabled=true}
  }
  let timer;
  p.content.oninput=()=>{clearTimeout(timer);timer=setTimeout(draw,105)};
  p.content.onchange=()=>{clearTimeout(timer);draw()};
  p.dialog.addEventListener('close',()=>clearTimeout(timer));
  draw();p.open(prior?kind:source.value?location:source);
}
