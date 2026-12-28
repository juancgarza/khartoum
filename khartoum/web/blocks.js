"use strict";
// The selected rectangle and the cell being edited are independent. Attach
// the rectangle to the two cursors so a normal move or tab switch drops it.
// Keep logical limits apart from the used extent passed to bounded tools.
const blockCursors=new WeakMap();
function activeBlock(){
  const item=blockCursors.get(a);
  return item?.corner===b?item.block:null;
}
function bindBlock(block){
  if(block)blockCursors.set(a,{corner:b,block});
}
function selectionLimits(){
  return activeBlock()?.limits||rect();
}
function activeBand(){
  const block=activeBlock();
  return block?.axis?block:null;
}
function bandAddress(block=activeBand(),r1c1=book.r1c1){
  const [l,t,r,d]=block.limits;
  if(block.axis==='both')return displayedAddress(block.limits);
  const row=block.axis==='y',p=row?t:l,q=row?d:r;
  const word=i=>r1c1?(row?'R':'C')+(i+1):row?String(i+1):col(i);
  return r1c1&&p===q?word(p):word(p)+':'+word(q);
}
function holdBlock(block,x,y,scroll=false){
  a={x,y};b={x,y};
  bindBlock(block);
  if(scroll)revealCell(x,y);
  highlight();
}
function holdRectangle(limits,point=a){
  let {x,y}=point;
  if(!inRect(x,y,limits))[x,y]=limits;
  if(gridState.x.hidden(x)||gridState.y.hidden(y)||!selectableCell(current(),x,y)){
    const candidate=firstInRectangle(limits);
    if(!candidate)return;
    [x,y]=candidate;
  }
  holdBlock({limits,work:limits},x,y);
}
function firstInRectangle([l,t,r,d]){
  if(gridState.x.hidden(l))l=gridState.x.next(l,1);
  if(gridState.y.hidden(t))t=gridState.y.next(t,1);
  if(l>r||t>d||gridState.x.hidden(l)||gridState.y.hidden(t))return;
  if(selectableCell(current(),l,t))return [l,t];
}
function selectBand(axis,from,to=from,point=a,scroll=false){
  const first=Math.min(from,to),last=Math.max(from,to);
  const all=[0,0,maxCols-1,maxRows-1];
  const limits=axis==='x'?[first,0,last,maxRows-1]:axis==='y'?[0,first,maxCols-1,last]:all;
  const x=axis==='x'?from:point.x,y=axis==='y'?from:point.y;
  const start=gridState.x.hidden(x)||gridState.y.hidden(y)||!selectableCell(current(),x,y)
    ?firstInRectangle(limits):[x,y];
  if(!start)return;
  // Copy, sort and other operations that require concrete data use the
  // populated part only. Formatting and navigation have the full bounds.
  const end=usedBounds(),work=limits.slice();
  if(axis!=='x')work[2]=Math.max(end.x,start[0]);
  if(axis!=='y')work[3]=Math.max(end.y,start[1]);
  holdBlock({axis,from,to,limits,work},...start,scroll);
}
function selectHeading(x,y,extend=false){
  if(x<0&&y<0)return selectBand('both',0);
  const axis=x<0?'y':'x',to=axis==='x'?x:y;
  const from=extend?a[axis]:to;
  const point={x:firstVisibleIndex(gridState.x),y:firstVisibleIndex(gridState.y)};
  selectBand(axis,from,to,point);
}
function sameSelection(range){
  return !activeAreas()&&selectionLimits().every((n,i)=>n===range[i]);
}
function selectSheetOrRegion(){
  if(activeBand())return selectBand('both',0);
  const table=tableAt();
  if(table){
    const data=tableBody(table);
    if(!sameSelection(table.range)&&data[1]<=data[3]&&!sameSelection(data))return holdRectangle(data);
    if(!sameSelection(table.range))return holdRectangle(table.range);
  }else{
    const region=regionAround();
    if(!sameSelection(region))return holdRectangle(region);
  }
  selectBand('both',0);
}
function selectAxisShortcut(axis){
  const table=tableAt(),bounds=selectionLimits();
  if(table&&!activeBand()){
    const [l,t,r,d]=table.range,[,start,,end]=tableBody(table);
    if(axis==='x'){
      const body=[a.x,start,a.x,end],column=[a.x,t,a.x,d];
      if(start<=end&&!sameSelection(body)&&!sameSelection(column))return holdRectangle(body);
      if(!sameSelection(column))return holdRectangle(column);
    }else{
      const row=[l,a.y,r,a.y];
      if(!sameSelection(row))return holdRectangle(row);
    }
  }
  const pos=axis==='x'?0:1;
  if(bounds[pos]===0&&bounds[pos+2]===(axis==='x'?maxCols:maxRows)-1)return selectBand('both',0);
  if(bounds[pos]===bounds[pos+2])return selectBand(axis,a[axis]);
  selectBand(axis,bounds[pos],bounds[pos+2]);
}
function extendBand(dx,dy){
  const block=activeBand();
  if(!block||block.axis!==(dx?'x':'y'))return false;
  const {axis,from,to}=block,next=gridState[axis].next(to,dx||dy);
  if(next!==to&&next<(dx?maxCols:maxRows)){
    selectBand(axis,from,next);
    revealCell(dx?next:a.x,dy?next:a.y);
  }
  return true;
}
function advanceCorner(){
  if(activeAreas())return;
  const limits=selectionLimits(),[l,t,r,d]=limits;
  if(l===r&&t===d)return;
  const corners=[[l,t],[r,t],[r,d],[l,d]].filter(([x,y],i,list)=>
    !list.slice(0,i).some(p=>x===p[0]&&y===p[1])&&
    !gridState.x.hidden(x)&&!gridState.y.hidden(y)&&selectableCell(current(),x,y));
  if(!corners.length)return;
  const index=corners.findIndex(([x,y])=>x===a.x&&y===a.y);
  holdBlock(activeBlock()||{limits,work:limits},...corners[(index+1)%corners.length],true);
}
// Walk the inner axis first (Enter down, Tab across), then wrap. No list
// of coordinates is constructed, including for a 1,048,576-row column.
function nextInBlock(byColumn,dir){
  const limits=selectionLimits(),[l,t,r,d]=limits;
  if(l===r&&t===d)return false;
  if(mergeAt(l,t)?.every((n,i)=>n===limits[i]))return false;
  const primary=byColumn?'y':'x',secondary=byColumn?'x':'y';
  const step=(key,i)=>{
    const axis=gridState[key],j=key==='x'?0:1;
    const lo=limits[j],hi=limits[j+2],next=axis.next(i,dir);
    if(next!==i&&next>=lo&&next<=hi&&!axis.hidden(next))return [next,false];
    let edge=dir>0?lo:hi;
    if(axis.hidden(edge))edge=axis.next(edge,dir);
    return [edge,true];
  };
  const point={...a};
  for(let index=0;index<blockLimit;index++){
    const merge=mergeAt(point.x,point.y);
    const edge=merge?merge[(byColumn?1:0)+(dir>0?2:0)]:point[primary];
    const [next,wrap]=step(primary,edge);
    point[primary]=next;
    if(wrap)point[secondary]=step(secondary,point[secondary])[0];
    const {x,y}=point;
    if(x===a.x&&y===a.y)return true;
    const m=mergeAt(x,y);
    if(m&&(m[0]!==x||m[1]!==y))continue;
    if(!inRect(x,y,limits)||gridState.x.hidden(x)||gridState.y.hidden(y)||!selectableCell(current(),x,y))continue;
    holdBlock(activeBlock()||{limits,work:limits},x,y,true);
    return true;
  }
  return true;
}

// Commands that store ranges (rules and names) may retain a whole axis.
// Data-producing tools keep their existing limits on materialized cells.
function storedArea(text){
  const word=text.trim().toUpperCase().replaceAll('$','');
  if(!/^(?:[A-Z]{1,3}:[A-Z]{1,3}|[1-9]\d{0,6}:[1-9]\d{0,6})$/.test(word))return rangeOf(text);
  const [left,right]=word.split(':'),p=addressPart(left),q=addressPart(right,true);
  if(!p||!q)throw Error('That reference falls outside the worksheet.');
  return [Math.min(p.column,q.column)-1,Math.min(p.row,q.row)-1,Math.max(p.column,q.column)-1,Math.max(p.row,q.row)-1];
}
function storedAddress(range){
  const [l,t,r,d]=range;
  if(t===0&&d===maxRows-1)return col(l)+':'+col(r);
  if(l===0&&r===maxCols-1)return (t+1)+':'+(d+1);
  return selectionAddress(range);
}
function headingSpan(axis,index){
  const held=activeBand();
  if(!held||held.axis!==axis)return [index,index];
  const offset=axis==='x'?0:1,l=held.limits[offset],r=held.limits[offset+2];
  return index>=l&&index<=r?[l,r]:[index,index];
}
function shiftBand(remove){
  const {axis,from,to}=activeBand();
  if(axis==='both')throw Error('Select specific rows or columns first.');
  const count=Math.abs(from-to)+1;
  if(count>50000)throw Error('Select at most 50,000 rows or columns at once.');
  shiftGrid(axis==='x'?'column':'row',remove,count);
  selectBand(axis,from,to);
}
