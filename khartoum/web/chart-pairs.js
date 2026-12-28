"use strict";
// In a scatter or bubble chart each series can have its own X values.
// Keep the references separate, including when they cover different rows.
function vectorLength(range){
  if(!Array.isArray(range)||range.length!==4||range.some(n=>!Number.isInteger(n)||n<0))return 0;
  const [x,y,r,d]=range;
  if(r<x||d<y||r>=maxCols||d>=maxRows||x!==r&&y!==d)return 0;
  return 1+r-x+d-y;
}
function vectorAt([x,y,r],i){
  return x===r?[x,y+i]:[x+i,y];
}
function pairBounds(pairs){
  const ranges=pairs.flatMap(g=>[g.range,g.xRange,g.sizeRange,g.header&&[...g.header,...g.header]].filter(Boolean));
  return [Math.min(...ranges.map(r=>r[0])),Math.min(...ranges.map(r=>r[1])),
    Math.max(...ranges.map(r=>r[2])),Math.max(...ranges.map(r=>r[3]))];
}
function usePairs(p,pairs){
  if(!pairs.length||pairs.length>16)throw Error('Choose one to 16 data series.');
  delete p.fields;delete p.seriesNames;delete p.labelRange;
  delete p.pivot;delete p.table;
  p.pairs=pairs;p.header=false;p.category=true;p.byRow=false;
  [p.l,p.t,p.r,p.d]=pairBounds(pairs);
}
function validateChartRanges(p){
  const invalid=()=>{throw Error('Invalid chart series ranges.')};
  const validName=name=>name==null||typeof name==='string'&&name.length<=512;
  if(p.seriesNames!=null&&(!Array.isArray(p.seriesNames)||p.seriesNames.length>16||p.seriesNames.some(name=>!validName(name))))invalid();
  if(p.categoryLevels!=null&&(!Number.isInteger(p.categoryLevels)||p.categoryLevels<2||p.categoryLevels>8||
    !p.category||xyPlot(p)||modernPlot(p)||p.labelRange||p.fields?.slice(1,p.categoryLevels).some((v,j)=>v!==p.fields[0]+j+1)))invalid();
  if(p.labelRange!=null&&(!p.category||xyPlot(p)||modernPlot(p)||!vectorLength(p.labelRange)||vectorLength(p.labelRange)>4096))invalid();
  if(p.pairs==null)return;
  if(!xyPlot(p)||p.fields||p.table||p.pivot||p.seriesNames||!p.category||p.header||p.byRow||
    !Array.isArray(p.pairs)||!p.pairs.length||p.pairs.length>16)invalid();
  let total=0;
  for(const [i,g] of p.pairs.entries()){
    if(!g||!validName(g.name)||g.header!=null&&(!Array.isArray(g.header)||g.header.length!==2||
      !vectorLength([...g.header,...g.header])))invalid();
    const n=vectorLength(g.range);
    if(!n||n>4096||vectorLength(g.xRange)!==n||(p.kind==='bubble'?vectorLength(g.sizeRange)!==n:g.sizeRange!=null))
      throw Error('Series '+(i+1)+' needs equally long rows or columns of 1–4,096 values each.');
    total+=n;
  }
  if(total>16384)throw Error('Use at most 16,384 points in one chart.');
  if(String(plotRange(p))!==String(pairBounds(p.pairs)))invalid();
}
function shiftChartVectors(p,shiftedRange,convert){
  const keep=[],next=[];
  for(const [i,g] of p.pairs.entries()){
    const v={...g,range:shiftedRange(g.range),xRange:shiftedRange(g.xRange)};
    if(g.sizeRange)v.sizeRange=shiftedRange(g.sizeRange);
    if(!v.range||!v.xRange||g.sizeRange&&!v.sizeRange)continue;
    if(g.header)v.header=convert(...g.header);
    keep.push(i);next.push(v);
  }
  if(!next.length)return null;
  for(const key of ['analysis','seriesColors'])if(p[key])p[key]=keep.map(i=>p[key][i]??null);
  usePairs(p,next);
  validateChartRanges(p);
  return p;
}
function readSeriesPairs(data,all,hidden,label,number){
  for(const g of data.series){
    g.categories=[];g.xData=[];g.indices=[];
    for(let j=0;j<vectorLength(g.range);j++){
      const x=vectorAt(g.xRange,j),y=vectorAt(g.range,j),size=g.sizeRange&&vectorAt(g.sizeRange,j);
      const value=number(...x);
      if(!all&&(value==null||hidden(x,g.xRange)||hidden(y,g.range)||size&&hidden(size,g.sizeRange)))continue;
      const text=label(x);
      g.indices.push(j);g.categories.push(text);g.xData.push(value);g.data.push(number(...y));
      if(size)g.sizes.push(number(...size));
      data.categories.push(text);data.xData.push(value);
    }
  }
}
function pairOptions(original,controls,update,drop){
  const {byRow,category,header,source}=controls;
  const panel=element('div','pair-options'),toggle=checkBox('Separate ranges per series',!!original.pairs);
  const inputs=element('div','pair-fields'),list=element('div','pair-list'),rows=[];
  const description=element('p');
  const lines=selectInput('Connect points',[['none','Markers only'],['straight','Straight lines'],['smooth','Smooth lines']],original.connect||'none');
  const markers=checkBox('Show markers',original.markers!==false);
  const lineOptions=group(labelled('Connect points',[lines]),markers.row);
  const append=(g={})=>{
    const j=rows.length+1;
    const name=textInput('Series '+j+' name',g.header?'='+ref(...g.header):g.name||'');
    name.maxLength=512;name.placeholder='Name or =B1';
    const range=(label,v)=>textInput('Series '+j+' '+label,v?selectionAddress(v):'');
    const x=range('X values',g.xRange),y=range('Y values',g.range),size=range('sizes',g.sizeRange);
    const sizes=labelled('Size',[size]);
    const remove=action('Remove',()=>{
      const k=rows.findIndex(r=>r.item===item);
      if(k<0||rows.length<2)return;
      drop(k);rows.splice(k,1);item.remove();renumber();update();
    },'outline');
    const item=element('div','pair-row'),caption=labelled('Series '+j,[name]);
    item.append(caption,labelled('X',[x]),labelled('Y',[y]),sizes,remove);
    list.append(item);rows.push({name,x,y,size,sizes,item,remove,caption});
    return name;
  };
  function renumber(){
    for(const [index,r] of rows.entries()){
      const text='Series '+(index+1);
      r.caption.firstChild.textContent=text;
      for(const [field,suffix] of [[r.name,'name'],[r.x,'X values'],[r.y,'Y values'],[r.size,'sizes']])
        field.setAttribute('aria-label',text+' '+suffix);
      r.remove.disabled=rows.length===1;
    }
    add.disabled=rows.length>=16;
  }
  const add=action('Add series',()=>{const focus=append();renumber();update();focus.focus()},'outline');
  inputs.append(description,list,add);
  panel.append(lineOptions,toggle.row,inputs);
  for(const g of original.pairs||[])append(g);
  renumber();
  const read=(p,linked)=>{
    const paired=xyPlot(p)&&!linked&&toggle.el.checked;
    panel.hidden=!xyPlot(p);
    toggle.row.hidden=!!linked;inputs.hidden=!paired;
    lineOptions.hidden=p.kind!=='scatter';
    delete p.pairs;delete p.connect;delete p.markers;
    if(!lineOptions.hidden){
      markers.el.disabled=lines.value==='none';
      if(lines.value!=='none'){
        p.connect=lines.value;
        if(!markers.el.checked)p.markers=false;
      }else markers.el.checked=true;
    }
    source.disabled=paired||!!linked;
    source.parentNode.hidden=paired;
    byRow.row.parentNode.hidden=paired;
    for(const box of [byRow,header,category])box.el.disabled=paired||!!linked?.pivot;
    if(!paired)return;
    if(!rows.length){
      const {series,points}=chartShape(p);
      if(series>0&&series<=16&&points>0){
        const src=plotSources(p);
        src.groups.forEach((g,i)=>append({...g,xRange:src.category,name:p.seriesNames?.[i]}));
      }
      if(!rows.length)append();
      renumber();
    }
    const bubble=p.kind==='bubble';
    for(const row of rows)row.sizes.hidden=!bubble;
    description.textContent='Use ranges on '+(p.sheet||current().name)+'. Enter a name or link a heading with =B1.';
    const readGroup=row=>{
      const text=row.name.value.trim();
      const g={xRange:rangeOf(row.x.value),range:rangeOf(row.y.value)};
      if(bubble)g.sizeRange=rangeOf(row.size.value);
      if(text.startsWith('=')){
        const r=rangeOf(text.slice(1));
        if(vectorLength(r)!==1)throw Error('Link the series name to one cell.');
        g.header=r.slice(0,2);
      }else if(text)g.name=text;
      return g;
    };
    usePairs(p,rows.map(readGroup));
    validateChartRanges(p);
  };
  return {panel,read};
}

// A bounded cubic through the original XY coordinates in worksheet order.
// Repeated or decreasing X values are meaningful for trajectories.
function smoothPlotPath(points){
  const control=(a,b,c,axis)=>Math.max(Math.min(b[axis],c[axis]),
    Math.min(Math.max(b[axis],c[axis]),b[axis]+(c[axis]-a[axis])/6));
  const handle=(a,b,c)=>[control(a,b,c,0),control(a,b,c,1)].join(',');
  let d='M'+points[0].join(',');
  for(let i=1;i<points.length;i++){
    const b=points[i-1],c=points[i];
    d+='C'+handle(points[i-2]||b,b,c)+' '+handle(points[i+1]||c,c,b)+' '+c.join(',');
  }
  return d;
}
