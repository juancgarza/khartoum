"use strict";
// A sparse selection belongs to a pair of grid cursors. Replacing a cursor
// (navigation, loading a file, or changing sheets) ends it automatically.
// Rectangle-only tools see just the active cell, never a box across holes.
const areaAnchors=new WeakMap();
const selectionKey=(x,y)=>y*maxCols+x;
const selectionPoint=id=>[id%maxCols,Math.floor(id/maxCols)];
function activeAreas(){
  const mask=areaAnchors.get(a);
  return mask?.corner===b?mask.group:null;
}
function bindAreas(group){
  if(group)areaAnchors.set(a,{corner:b,group});
}
function selectedCell(x,y){
  if(x<0||y<0||x>=maxCols||y>=maxRows)return false;
  const mask=activeAreas();
  return mask?mask.cells.has(selectionKey(x,y)):inRect(x,y,selectionLimits());
}
function requireRectangle(){
  if(activeAreas())throw Error('For this command, select one rectangular range.');
}
function areaRange([l,t,r,d],fn){
  safeArea(l,t,r,d);
  for(let y=t;y<=d;y++)for(let x=l;x<=r;x++)fn(x,y);
}
function collectAreas(){
  const mask=activeAreas();
  if(mask)return new Set(mask.ids);
  const cells=new Set();
  areaRange(rect(),(x,y)=>{if(selectableCell(current(),x,y))cells.add(selectionKey(x,y))});
  return cells;
}
function forAreas(fn,visible=false){
  const mask=activeAreas();
  if(!mask)return false;
  const filter=visible&&editingFiltered();
  for(const id of mask.ids){
    const x=id%maxCols,y=Math.floor(id/maxCols);
    if(!filter||!gridState.y.hidden(y))fn(x,y);
  }
  return true;
}
// Combine consecutive row runs of equal width into rectangular addresses.
// This stays proportional to the selected cells even at XFD1048576.
function describeAreas(ids,limit=64){
  const areas=[],open=new Map();
  let i=0;
  while(i<ids.length){
    const [l,y]=selectionPoint(ids[i++]);
    let r=l;
    while(i<ids.length&&r<maxCols-1&&ids[i]===ids[i-1]+1){r++;i++}
    const last=open.get(l);
    if(last&&last[2]===r&&last[3]+1===y)last[3]=y;
    else{
      if(areas.length>=limit)return null;
      const group=[l,y,r,y];areas.push(group);open.set(l,group);
    }
  }
  return areas;
}
function areaGroup(cells){
  if(!cells.size)throw Error('No cells were found.');
  if(cells.size>blockLimit)throw Error('Select at most 250,000 cells at once.');
  const ids=Array.from(cells).sort((x,y)=>x-y),cols=new Set(),rows=new Set();
  for(const id of ids){cols.add(id%maxCols);rows.add(Math.floor(id/maxCols))}
  const columns=Array.from(cols).sort((a,b)=>a-b),lines=Array.from(rows);
  const bounds=[columns[0],lines[0],columns.at(-1),lines.at(-1)];
  const rectangles=describeAreas(ids),text=rectangles?.map(selectionAddress).join(',')||'';
  return {cells,ids,cols,rows,columns,lines,bounds,rectangles,text};
}
function selectAreas(cells,preferred,scroll=true,keep=false){
  const mask=areaGroup(cells);
  const visible=id=>!gridState.x.hidden(id%maxCols)&&!gridState.y.hidden(Math.floor(id/maxCols));
  const first=cells.has(preferred)&&visible(preferred)?preferred:mask.ids.find(visible)??mask.ids[0];
  const [x,y]=selectionPoint(first);
  if(!keep&&mask.rectangles?.length===1&&x===mask.bounds[0]&&y===mask.bounds[1])return selectRect(mask.bounds,scroll);
  a={x,y};b={x,y};
  if(mask.ids.length>1)bindAreas(mask);
  if(scroll&&visible(first))revealCell(x,y);
  highlight();
}
function nextInSelection(byColumn,direction){
  const mask=activeAreas();
  if(!mask)return nextInBlock(byColumn,direction);
  if(byColumn&&!mask.byColumn)mask.byColumn=[...mask.ids].sort((x,y)=>x%maxCols-y%maxCols||x-y);
  const order=byColumn?mask.byColumn:mask.ids,start=order.indexOf(selectionKey(a.x,a.y));
  for(let i=1;i<=order.length;i++){
    const [x,y]=selectionPoint(order[(start+direction*i+order.length)%order.length]);
    if(gridState.y.hidden(y)||gridState.x.hidden(x)||!selectableCell(current(),x,y))continue;
    a={x,y};b={x,y};bindAreas(mask);revealCell(x,y);highlight();break;
  }
  return true;
}
let selectionBrush;
function startAddSelection(x,y,mouse){
  const base=collectAreas();
  if(x<0||y<0){
    const end=usedBounds();
    const region=x<0?[0,y,Math.max(end.x,gridState.columns.at(-1)||0),y]:
      [x,0,x,Math.max(end.y,gridState.lines.at(-1)||0)];
    if(x<0&&y<0)return selectHeading(x,y,false);
    return combineArea(base,region,false);
  }
  if(!selectableCell(current(),x,y))return;
  const remove=base.has(selectionKey(x,y));
  if(mouse){drag=true;selectionBrush={base,x,y,remove,last:selectionKey(x,y)}}
  combineArea(base,[x,y,x,y],remove);
}
function combineArea(base,region,remove){
  const cells=new Set(base);
  areaRange(region,(x,y)=>{
    if(!selectableCell(current(),x,y))return;
    if(remove)cells.delete(selectionKey(x,y));else cells.add(selectionKey(x,y));
  });
  if(!cells.size)return select(region[0],region[1],false,false);
  selectAreas(cells,remove?selectionKey(a.x,a.y):selectionKey(region[0],region[1]),false,true);
}
function extendAddSelection(x,y){
  const mark=selectionBrush,next=selectionKey(x,y);
  if(next===mark.last)return;
  mark.last=next;
  const range=[Math.min(x,mark.x),Math.min(y,mark.y),Math.max(x,mark.x),Math.max(y,mark.y)];
  combineArea(mark.base,range,mark.remove);
}
function areaAddresses(input){
  let quoted=false,brackets=0,start=0;
  const parts=[];
  for(let i=0;i<input.length;i++){
    const c=input[i];
    if(c==="'"&&!brackets){
      if(quoted&&input[i+1]==="'"){i++;continue}
      quoted=!quoted;
    }
    if(quoted)continue;
    if(c==='[')brackets++;
    if(c===']')brackets--;
    if(c===','&&!brackets){parts.push(input.slice(start,i).trim());start=i+1}
  }
  parts.push(input.slice(start).trim());
  return parts;
}
function goToAreas(parts){
  if(parts.length>4096)throw Error('Enter at most 4,096 ranges.');
  const cells=new Set();
  let i,total=0,first;
  for(const text of parts){
    const source=sourceArea(text,i??book.index);
    if(i!=null&&source.i!==i)throw Error('Choose ranges on one worksheet.');
    i=source.i;
    const [l,t,r,d]=source.range;
    total+=(r-l+1)*(d-t+1);
    if(total>blockLimit)throw Error('Select at most 250,000 cells at once.');
    areaRange(source.range,(x,y)=>{
      if(!selectableCell(book.sheets[i],x,y))throw Error('That cell cannot be selected on the protected sheet.');
      const id=selectionKey(x,y);
      cells.add(id);first??=id;
    });
  }
  if(book.sheets[i]?.hidden)throw Error('Unhide that sheet first.');
  if(i!==book.index)switchTo(i);
  selectAreas(cells,first,true,true);
}

function selectionAreas(){
  const mask=activeAreas();
  if(!mask)return [selectionLimits().slice()];
  const groups=mask.rectangles||describeAreas(mask.ids,1024);
  if(!groups)throw Error('Select at most 1,024 ranges to apply a rule.');
  return groups;
}
function areaListText(){
  return selectionAreas().map(storedAddress).join(', ');
}
function selectedSummary(){
  const mask=activeAreas();
  if(!mask)return activeBand()?bandAddress():selectionAddress();
  return mask.text&&mask.text.length<=64?mask.text:mask.ids.length.toLocaleString('en-US')+' cells';
}
