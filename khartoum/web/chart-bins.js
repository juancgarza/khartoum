"use strict";
// Keep raw point indices for subtotal positions when a filter hides rows.
function waterfallPoints(p,data){
  const totals=new Set(p.modern?.totals||[]),points=[];
  let balance=0;
  for(const [i,value] of data.series[0].data.entries()){
    if(!Number.isFinite(value))continue;
    const index=data.indices[i],total=totals.has(index),start=total?0:balance;
    balance=start+value;
    if(!Number.isFinite(balance))throw RangeError('The running total is too large.');
    points.push({index,start,end:balance,value,name:data.categories[i]||String(index+1),total});
  }
  return points;
}
function binBoundary(n){
  return Number(n.toPrecision(10)).toLocaleString('en-US',{maximumSignificantDigits:10});
}
function histogramIntervals(values,options){
  if(!values.length)return [];
  const {mode,underflow,overflow,closed}=options;
  const right=closed!=='l',bottom=underflow!=null,top=overflow!=null;
  const start=underflow??Math.min(...values),end=overflow??Math.max(...values);
  const span=end-start,rows=[];
  if(!Number.isFinite(span))throw RangeError('The range of values is too large.');
  let step=options.width,count;
  if(mode==='count'){
    count=options.count-Number(bottom)-Number(top);
    step=span/count;
  }else{
    if(mode!=='width'){
      // Scott's normal reference rule with sample standard deviation.
      let mean=0,m2=0,n=0;
      for(const v of values){
        const d=v-mean;mean+=d/++n;m2+=d*(v-mean);
      }
      step=3.5*Math.sqrt(m2/Math.max(1,n-1))/Math.cbrt(n)||span;
    }
    count=step>0?Math.max(1,Math.ceil(span/step-1e-12)):1;
  }
  if(count>512-Number(top)-Number(bottom))throw RangeError('Choose a wider interval to keep 512 bins or fewer.');
  if(span===0)count=1;
  if(span<0)count=0;
  if(count&&span>0&&(!(step>0)||!Number.isFinite(step)||step+start===start))
    throw RangeError('Choose a bin width that can be represented at this scale.');
  if(bottom)rows.push({name:(right?'≤ ':'< ')+binBoundary(start),value:0,upper:start});
  for(let j=0;j<count;j++){
    const a=start+step*j;
    const b=j===count-1&&(top||mode==='count'||span===0)?end:start+step*(j+1);
    const closedStart=!right||!bottom&&j===0;
    const closedEnd=right||!top&&j===count-1;
    const range=(closedStart?'[':'(')+binBoundary(a)+', '+binBoundary(b)+(closedEnd?']':')');
    rows.push({value:0,name:span===0?binBoundary(start):range,lower:a,upper:b});
  }
  if(top)rows.push({name:(right?'> ':'≥ ')+binBoundary(end),value:0,lower:end});
  for(const v of values){
    const z=(v-start)/step,round=Math.round(z);
    const fraction=Math.abs(z-round)<1e-12?round:z;
    const j=right?Math.ceil(fraction)-1:Math.floor(fraction);
    const bin=bottom&&(right?v<=start:v<start)?0:top&&(right?v>end:v>=end)?rows.length-1:
      Number(bottom)+(span===0?0:Math.max(0,Math.min(count-1,j)));
    if(!rows[bin])throw RangeError('Check the histogram limits.');
    rows[bin].value++;
  }
  return rows;
}
function chartBins(p,data){
  const options=p.modern||{},values=data.series[0].data;
  let bins;
  if(options.mode==='category'){
    const groups=new Map();
    for(const [i,v] of values.entries()){
      if(!Number.isFinite(v))continue;
      const name=data.categories[i]||'(Blank)',key=name.toUpperCase();
      if(!groups.has(key))groups.set(key,{name,value:0});
      groups.get(key).value+=v;
    }
    bins=[...groups.values()];
  }else bins=histogramIntervals(values.filter(Number.isFinite),options);
  if(bins.some(bin=>!Number.isFinite(bin.value)))throw RangeError('The category total is too large.');
  if(p.kind==='pareto'){
    bins.sort((a,b)=>b.value-a.value);
    const sum=bins.reduce((s,b)=>s+b.value,0);
    let partial=0;
    for(const b of bins){
      partial+=b.value;
      b.fraction=sum>0?partial/sum:0;
    }
  }
  return bins;
}
function boxStatistics(values,inclusive=false){
  const ordered=values.filter(Number.isFinite).sort((a,b)=>a-b);
  const n=ordered.length;
  if(!n)return null;
  const median=(a,b)=>{
    const k=Math.floor((a+b)/2);
    return (b-a)%2?ordered[k]:ordered[k-1]/2+ordered[k]/2;
  };
  const half=Math.max(1,inclusive?Math.ceil(n/2):Math.floor(n/2));
  const q1=median(0,half),q3=median(n-half,n),q2=median(0,n),tail=1.5*(q3-q1);
  const inner=[],outliers=[];
  for(const v of ordered)(v<q1-tail||v>q3+tail?outliers:inner).push(v);
  const mean=ordered.reduce((s,v)=>s+v/n,0);
  return {n,q1,q2,q3,mean,inner,outliers,min:inner[0],max:inner.at(-1)};
}
function boxGroups(p,data){
  const categories=new Map();
  for(const [i,category] of data.categories.entries()){
    const name=p.category?category||'(Blank)':'',key=name.toUpperCase();
    if(!categories.has(key))categories.set(key,{name,values:data.series.map(()=>[])});
    data.series.forEach((s,j)=>{if(Number.isFinite(s.data[i]))categories.get(key).values[j].push(s.data[i])});
  }
  const out=[];
  for(const {name,values} of categories.values())values.forEach((v,j)=>{
    const stats=boxStatistics(v,p.modern?.quartile==='inclusive');
    if(stats)out.push({...stats,series:j,name:name&&data.series.length>1?name+' · '+data.series[j].name:name||data.series[j].name});
  });
  return out;
}
