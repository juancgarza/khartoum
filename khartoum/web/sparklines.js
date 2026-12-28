"use strict";
// Sparkline groups are drawing metadata. A destination can hold a value,
// a formula or nothing at all and remains a normal calculation cell.
const sparkTypes=[['line','Line'],['column','Column'],['stacked','Win/loss']];
const sparkColors={series:'#d21e45',negative:'#5277ba',axis:'#8d8588',markers:'#a7512c',first:'#9676d5',
  last:'#881435',high:'#168567',low:'#4666ae'};
const sparkFlags=['markers','high','low','first','last','negative','displayXAxis','displayHidden','rightToLeft'];
const sparkDefaults={kind:'line',weight:1.25,blanks:'gap',minAxisType:'individual',maxAxisType:'individual'};
const sparkPointLimit=1500000;
function sparkGroup(group){
  return {...sparkDefaults,...group,colors:{...sparkColors,...group.colors}};
}
function sparkSource(text,tab){
  if(typeof text!=='string'||text.length>130)throw Error('Invalid sparkline range.');
  const src=text.trim().replace(/^=/,'');
  const bang=src.lastIndexOf('!'),label=src.slice(0,bang);
  let sheet=bang<0?tab:label;
  if(bang>=0&&label.startsWith("'")&&label.endsWith("'"))sheet=label.slice(1,-1).replaceAll("''","'");
  if(!sheet||/[\[\]:]/.test(sheet))throw Error('Choose a worksheet in this workbook.');
  const area=src.slice(bang+1);
  if(!area.split(':').every(isA1Address))throw Error('Choose one row or column for each sparkline.');
  const range=rangeOf(area),[l,t,r,d]=range;
  if(l!==r&&t!==d)throw Error('A sparkline needs a single row or column.');
  return {sheet,range,count:Math.max(r-l,d-t)+1};
}
function checkSparkGroup(g,tab,used=new Set()){
  if(!sparkTypes.some(([k])=>g?.kind===k)||!Array.isArray(g.series)||!g.series.length||
    !['gap','span','zero'].includes(g.blanks)||!Number.isFinite(g.weight)||g.weight<0||g.weight>1584||
    sparkFlags.some(k=>g[k]!=null&&typeof g[k]!=='boolean'))throw Error('Invalid sparkline settings.');
  for(const key of Object.keys(sparkColors))
    if(!/^#[0-9a-f]{6}$/i.test(g.colors?.[key]))throw Error('Choose a valid sparkline color.');
  for(const [k,v] of [['minAxisType','manualMin'],['maxAxisType','manualMax']]){
    if(!['individual','group','custom'].includes(g[k])||g[k]==='custom'&&!Number.isFinite(g[v]))
      throw Error('Enter a number for the custom axis limit.');
  }
  if(g.minAxisType==='custom'&&g.maxAxisType==='custom'&&g.manualMin>=g.manualMax)
    throw Error('The maximum must be greater than the minimum.');
  const dates=g.dates?sparkSource(g.dates,tab):null;
  let points=0;
  for(const item of g.series){
    if(!item||typeof item.address!=='string'||!isA1Address(item.address)||item.address!==item.address.toUpperCase()||
      item.address.includes('$')||used.has(item.address))throw Error('Choose one empty sparkline location for each series.');
    used.add(item.address);
    const data=sparkSource(item.data,tab);
    if(dates&&data.count!==dates.count)throw Error('Use one date for every data point.');
    points+=data.count;
  }
  return points;
}
function validateSparks(s){
  if(s.sparklines!=null&&!Array.isArray(s.sparklines))throw Error('Invalid sparkline groups.');
  const used=new Set();let total=0;
  for(const g of s.sparklines||[]){
    total+=checkSparkGroup(g,s.name,used);
    if(total>sparkPointLimit)throw Error('Use at most 1,500,000 sparkline data points per worksheet.');
  }
}
function sparkReferences(g){
  return [...g.series.map(item=>item.data),...(g.dates?[g.dates]:[])];
}
function shiftSparkCells(s,convert){
  if(!s.sparklines)return;
  s.sparklines=s.sparklines.filter(group=>{
    group.series=group.series.filter(item=>{
      const dest=convert(...position(item.address));
      if(dest)item.address=ref(...dest);
      return dest;
    });
    return group.series.length;
  });
}
function repairSparkGroups(){
  // A whole source can disappear on row, column or sheet deletion. Keep
  // unaffected points and revert to even spacing if the date axis vanished.
  for(const s of book.sheets)if(s.sparklines){
    s.sparklines=s.sparklines.filter(g=>{
      g.series=g.series.filter(item=>!item.data.includes('#REF!'));
      if(g.dates){
        if(g.dates.includes('#REF!')||g.series.some(item=>sparkSource(item.data,s.name).count!==sparkSource(g.dates,s.name).count))delete g.dates;
      }
      return g.series.length;
    });
    validateSparks(s);
  }
}
function newSparkGroups(s,items,exclude){
  const replaced=new Set(items.flatMap(g=>g.series.map(item=>item.address)));
  s.sparklines=[...(s.sparklines||[]).filter(g=>g!==exclude).map(g=>({...g,
    series:g.series.filter(item=>!replaced.has(item.address))})).filter(g=>g.series.length),...items];
  validateSparks(s);
}
function clearSparks(range,all=false){
  change(()=>{
    const s=current();
    s.sparklines=(s.sparklines||[]).map(g=>{
      const series=g.series.filter(item=>!inRect(...position(item.address),range));
      return all&&series.length!==g.series.length?null:{...g,series};
    }).filter(g=>g?.series.length);
    if(!s.sparklines.length)delete s.sparklines;
    clearBounds(s);
  },true);
}
let sparkMap=new WeakMap(),sparkGeometry=new WeakMap();
function resetSparks(){
  sparkMap=new WeakMap();sparkGeometry=new WeakMap();
}
function sparkAt(x=a.x,y=a.y,s=current()){
  if(!s.sparklines?.length)return;
  let map=sparkMap.get(s);
  if(!map){
    map=new Map();
    for(const group of s.sparklines)for(const item of group.series)map.set(item.address,{group,item});
    sparkMap.set(s,map);
  }
  return map.get(ref(x,y));
}
function sparkRead(text){
  const {sheet,range:[l,t,r],count}=sparkSource(text,current().name);
  const i=book.sheets.findIndex(s=>s.name.toLowerCase()===sheet.toLowerCase());
  if(i<0)throw Error('Unknown sparkline worksheet '+sheet+'.');
  const s=book.sheets[i],cols=new Set(hiddenAxis(s,'x')),rows=new Set(hiddenAxis(s,'y')),filters=model.filteredRows[i];
  return j=>{
    const x=l===r?l:l+j,y=l===r?t+j:t;
    const cell=j<count&&model.getCell(i,y+1,x+1);
    return {n:cell?.type===1&&Number.isFinite(+cell.text)?+cell.text:null,error:cell?.type===16,
      hidden:cols.has(x)||rows.has(y)||filters.has(y)};
  };
}
function sparkStats(group){
  let stats=sparkGeometry.get(group);
  if(stats)return stats;
  const series=new Map(),dates=group.dates?sparkRead(group.dates):null;
  let min=Infinity,max=-Infinity;
  for(const item of group.series){
    const read=sparkRead(item.data),{count}=sparkSource(item.data,current().name);
    const pts=[];
    let low=Infinity,high=-Infinity;
    for(let j=0;j<count;j++){
      const value=read(j);
      if(value.hidden&&!group.displayHidden)continue;
      const date=dates?dates(j).n:pts.length;
      if(date==null)continue;
      const n=value.n??(!value.error&&group.blanks==='zero'?0:null);
      pts.push({n,date});
      if(n==null)continue;
      low=Math.min(low,n);high=Math.max(high,n);
    }
    if(dates)pts.sort((a,b)=>a.date-b.date);
    min=Math.min(min,low);max=Math.max(max,high);
    series.set(item,{pts,low,high});
  }
  stats={min,max,series};
  sparkGeometry.set(group,stats);return stats;
}
function sparkBounds(g,stats,data){
  if(g.kind==='stacked')return [-1,1];
  const bars=g.kind==='column';
  let low=g.minAxisType==='group'?stats.min:data.low;
  let high=g.maxAxisType==='group'?stats.max:data.high;
  if(bars){low=Math.min(0,low);high=Math.max(0,high)}
  if(g.minAxisType==='custom')low=g.manualMin;
  if(g.maxAxisType==='custom')high=g.manualMax;
  if(!(high>low)){
    const span=Math.max(1,Math.abs(low)*.02);
    if(g.minAxisType==='custom')high=low+span;
    else if(g.maxAxisType==='custom')low=high-span;
    else {low-=span;high+=span}
  }
  return [low,high];
}

// Clipboard and the fill handle move the drawing independently of the
// cell contents. Pasting only values or formulas leaves the drawing alone.
function transferSparks(copies,source,cut=false){
  if(!copies.length)return;
  const dest=current(),added=new Map(),moved=new Set();
  for(const {spark:{group,item},x,y} of copies){
    const [cx,cy]=position(item.address);
    const data=cut?item.data:translated('='+item.data,x-cx,y-cy).slice(1);
    if(data.includes('#REF!'))throw Error('This would move a sparkline source outside the worksheet.');
    const entry={address:ref(x,y),data};
    if(!added.has(group))added.set(group,[]);
    added.get(group).push(entry);
    if(cut)moved.add(item.address);
  }
  const replaced=new Set(copies.map(({x,y})=>ref(x,y)));
  const prune=(s,addresses)=>{
    s.sparklines=s.sparklines.filter(g=>{
      g.series=g.series.filter(item=>!addresses.has(item.address));
      return g.series.length;
    });
    clearBounds(s);
  };
  if(cut)prune(source,moved);
  if(dest.sparklines?.length)prune(dest,replaced);
  for(const [g,items] of added){
    if(source===dest&&dest.sparklines?.includes(g))g.series.push(...items);
    else (dest.sparklines??=[]).push({...structuredClone(g),series:items});
  }
  validateSparks(dest);
  clearBounds(dest);
}
