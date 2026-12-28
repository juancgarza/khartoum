"use strict";
function seriesNumbers(lines){
  if(!lines.length)return [];
  if(book.date1904)lines=lines.map(item=>({...item,date1904:true}));
  const {memory,blood_alloc,blood_free,fill_series}=engine;
  const text=runBloodWorkbook({memory,blood_alloc,blood_free,calculate_workbook:fill_series},JSON.stringify(lines),0);
  return JSON.parse(text).map(line=>line.values);
}
function fillDateAt(x,y){
  const st=styleAt(x,y),cell=model.getCell(book.index,y+1,x+1);
  if(cell?.type!==1)return false;
  return ['date','datetime'].includes(st.format)||!!(st.numFmt&&Codec.SSF.is_date(st.numFmt))||
    /^\d{4}-\d\d-\d\d/.test(cell.formatted)||/^\d{1,4}[-/]\d\d?[-/]\d{1,4}(?: |$)/.test(raw(x,y));
}
function seriesValue(n){
  // Suppress arithmetic roundoff in the last displayed decimal.
  return String(Number(n.toPrecision(15)));
}
function seriesStyle(x,y,date){
  const style=styleAt(x,y);
  if(!date||style.numFmt&&Codec.SSF.is_date(style.numFmt)||['date','datetime'].includes(style.format))return style;
  return {...style,format:Number.isInteger(numberAt(x,y))?'date':'datetime',numFmt:''};
}
function fillCheckCell(x,y){
  if(mergeAt(x,y))throw Error('Unmerge the cells before filling.');
  const structure=model.getCellArrayStructure(book.index,y+1,x+1);
  if(structure.ArrayChild||structure.DynamicChild)throw Error('Edit the first cell of this array formula.');
  requireWritable(current(),x,y);
}
function seriesStop(text,date){
  text=text.trim();
  if(!text)return '';
  const n=date?excelDate(text):Number(text);
  if(!Number.isFinite(n))throw Error(date?'Enter the stop date as YYYY-MM-DD.':'Enter a number for the stop value.');
  return String(n);
}
function seriesPlan({range,down,kind,unit,step,stop,trend}){
  safeArea(...range);
  const [l,t,r,d]=range,date=kind==='date';
  const laneCount=down?r-l+1:d-t+1,span=down?d-t+1:r-l+1;
  const filter=activeFilters().length,empty=span===1&&laneCount===1;
  const lines=[],lanes=[];
  if(empty&&!stop)throw Error('Choose a range to fill or enter a stop value.');
  if(!trend&&(!step.trim()||!Number.isFinite(Number(step))))throw Error('Enter a numeric step.');
  if(trend)stop='';
  const cap=down?maxRows-t:maxCols-l;
  let count=empty?Math.min(cap,blockLimit):span;
  if(laneCount*count>blockLimit)throw Error('Fill at most 250,000 cells at a time.');
  const indexes=[];
  for(let i=0;i<count;i++)if(!filter||!down||!gridState.y.hidden(t+i))indexes.push(i);
  if(!indexes.length||indexes[0]!==0)throw Error('Start the series in a visible cell.');
  count=indexes.length;
  if(empty&&filter&&down)throw Error('Select a destination range before filling filtered rows.');
  for(let j=0;j<laneCount;j++){
    const x=l+(down?j:0),y=t+(down?0:j);
    if(!down&&filter&&gridState.y.hidden(y))continue;
    const point=i=>down?[x,y+indexes[i]]:[x+indexes[i],y];
    const seeds=[];
    for(const i of indexes.keys()){
      const [cx,cy]=point(i),n=numberAt(cx,cy);
      if(n==null)break;
      seeds.push(n);
      if(!trend)break;
    }
    if(!seeds.length)throw Error('Start with a number or date in '+ref(x,y)+'.');
    if(trend&&seeds.length<2)throw Error('Start with two or more adjacent numbers for a trend.');
    if(seeds.length>=count)throw Error('Select additional cells to extend the series.');
    const mode=trend?kind==='growth'?'logFit':'fit':date?unit:kind;
    lines.push({mode,seeds,step:trend?1:Number(step),stop:seriesStop(stop,date),from:0,count});
    lanes.push({x,y,point,seeds,style:seriesStyle(x,y,date)});
  }
  const results=seriesNumbers(lines),edits=[];
  let overwritten=0;
  results.forEach((values,j)=>{
    const lane=lanes[j];
    if(empty&&values.length===count&&Number(stop)!==values.at(-1)){
      if(cap>count)throw Error('Choose a shorter series or select a specific destination range.');
    }
    for(let i=lane.seeds.length;i<values.length;i++){
      const [x,y]=lane.point(i);
      if(raw(x,y))overwritten++;
      edits.push({x,y,v:seriesValue(values[i]),style:lane.style});
    }
  });
  if(!edits.length)throw Error('The stop value leaves no additional cells to fill.');
  const dest=empty?[l,t,edits.at(-1).x,edits.at(-1).y]:range;
  return {edits,dest,overwritten,owner:current(),revision:storageState.latest};
}
function applySeries(plan){
  if(!plan||plan.owner!==current()||plan.revision!==storageState.latest)throw Error('Preview the series again.');
  change(()=>{
    for(const {x,y,v,style} of plan.edits){
      fillCheckCell(x,y);
      set(x,y,v);duplicateStyle(x,y,style);
    }
  });
  selectRect(plan.dest);
}
