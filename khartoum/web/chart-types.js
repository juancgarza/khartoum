"use strict";
const extraPlotKinds=[
  ['stackedBar','Stacked bar'],['percentColumn','100% stacked column'],['percentBar','100% stacked bar'],
  ['stackedArea','Stacked area'],['percentArea','100% stacked area'],
  ['stackedLine','Stacked line'],['percentLine','100% stacked line'],
  ['combo','Combo'],['radar','Radar'],['filledRadar','Filled radar'],
  ['bubble','Bubble'],['stock','Stock']
];
function chartKind(kind){
  const percent=kind.startsWith('percent'),stack=percent||kind==='stack'||kind.startsWith('stacked');
  const view=depthKind(kind);
  if(view)return {family:view[2],stack,percent,group:view[3]};
  const family=kind==='stack'?'column':kind==='filledRadar'?'radar':kind.replace(/^(percent|stacked)/,'').toLowerCase();
  return {family,stack,percent,group:stack?(percent?'percentStacked':'stacked'):'standard'};
}
function groupedKind(kind,group){
  if(group!=='stacked'&&group!=='percentStacked')return kind;
  if(group==='stacked'&&kind==='column')return 'stack';
  return (group==='stacked'?'stacked':'percent')+kind[0].toUpperCase()+kind.slice(1);
}
const xyPlot=p=>p.kind==='scatter'||p.kind==='bubble';
const comboKinds=[['column','Column'],['line','Line'],['area','Area']];
function comboSeries(p,n){
  return seq(n).map(j=>{
    if(p.kind!=='combo')return {kind:chartKind(p.kind).family,secondary:false};
    const config=p.combo?.[j];
    if(config)return config;
    return j===n-1?{kind:'line',secondary:true}:{kind:'column',secondary:false};
  });
}
function checkSeries(p){
  validateChartStatistics(p);checkModernPlot(p);checkChartView(p);
  if(p.connect!=null&&(p.kind!=='scatter'||!['straight','smooth'].includes(p.connect))||
     p.markers!=null&&(!p.connect||typeof p.markers!=='boolean'))throw Error('Invalid scatter style.');
  if(p.hole!=null&&(p.kind!=='doughnut'||!Number.isInteger(p.hole)||p.hole<10||p.hole>90))throw Error('Choose a hole size from 10 to 90%.');
  if(p.angle!=null&&(!['pie','doughnut'].includes(p.kind)||!Number.isInteger(p.angle)||p.angle<0||p.angle>360))
    throw Error('Enter a first slice angle from 0 to 360 degrees.');
  const {series,points}=chartShape(p);
  const invalid=()=>{throw Error('Invalid chart series settings.')};
  if(p.combo!=null&&(!Array.isArray(p.combo)||p.combo.length>16||p.combo.some(c=>
    !c||!comboKinds.some(([kind])=>c.kind===kind)||typeof c.secondary!=='boolean')))invalid();
  if(p.kind==='combo'){
    if(series<2)throw Error('Include two or more numeric series for a combination chart.');
    const options=comboSeries(p,series);
    if(options.every(o=>o.secondary))throw Error('Keep at least one series on the primary axis.');
    if(options.every(o=>!o.secondary&&o.kind===options[0].kind))throw Error('Use two chart types or assign a series to the secondary axis.');
  }
  if(p.kind==='stock'&&![3,4].includes(series))throw Error('Select High, Low, Close values, optionally preceded by Open.');
  if(p.kind==='bubble'&&(!p.category||series%2!==0))
    throw Error('Choose a numeric X column and one or more pairs of Y and bubble size columns.');
  if(['radar','filledRadar'].includes(p.kind)&&(points<3||points>128))throw Error('Use 3–128 categories for a radar chart.');
  if(p.seriesColors&&(!Array.isArray(p.seriesColors)||p.seriesColors.length>16||
    p.seriesColors.some(c=>c!=null&&!/^#[\da-f]{6}$/i.test(c))))invalid();
  if(['xTitle','yTitle','secondaryTitle'].some(k=>p[k]!=null&&(typeof p[k]!=='string'||p[k].length>160)))invalid();
}
function chartScale(values,fit=false){
  const finite=values.filter(Number.isFinite);
  let lo=Math.min(0,...finite),hi=Math.max(0,...finite);
  if(fit&&finite.length){
    lo=Math.min(...finite);hi=Math.max(...finite);
    const margin=hi===lo?Math.abs(lo)*.05||1:(hi-lo)*.06;
    lo-=margin;hi+=margin;
  }
  if(lo===hi)hi=lo+1;
  const target=(hi-lo)/4||1,base=10**Math.floor(Math.log10(target))||1;
  const step=([1,2,2.5,5,10].find(v=>v*base>=target)||10)*base;
  const low=Math.floor(lo/step)*step,high=Math.ceil(hi/step)*step;
  if(!Number.isFinite(high-low)||low>=high)return {low:0,high:1,step:.25,ticks:4};
  return {low,high,step,ticks:Math.min(12,Math.round((high-low)/step))};
}
function stackedData(series,n,percent){
  const up=seq(n).map(()=>0),down=up.slice();
  const base=percent?seq(n).map(i=>series.reduce((sum,v)=>sum+Math.abs(v.data[i]||0),0)):null;
  return series.map(s=>{
    const start=[],end=[];
    for(const [i,raw] of s.data.entries()){
      const v=percent?(base[i]?raw/base[i]:0):raw;
      const sum=v<0?down:up;
      start.push(sum[i]);
      if(raw!=null)sum[i]+=v;
      end.push(raw==null?null:sum[i]);
    }
    return {start,end};
  });
}
