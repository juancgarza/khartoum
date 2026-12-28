"use strict";
// Store one interval per group, independent of manual hides and AutoFilter.
// Per-coordinate depths and button positions are derived on demand.
const outlineKey=axis=>axis==='x'?'columns':'rows';
const outlineLimit=axis=>axis==='x'?maxCols:maxRows;
const outlineBefore=(o,axis)=>!!o?.[axis==='x'?'left':'above'];
const outlineSummary=(o,axis,g)=>outlineBefore(o,axis)?g[0]-1:g[1]+1;
function outlineGroups(s,axis){
  return s.outline?.[outlineKey(axis)]||[];
}
function validateOutline(s){
  for(const axis of ['x','y']){
    const groups=outlineGroups(s,axis),end=outlineLimit(axis);
    let total=0;
    if(!Array.isArray(groups))throw Error('Invalid worksheet outline.');
    for(const span of groups){
      if(!Array.isArray(span)||span.length!==4)throw Error('Invalid outline span.');
      const [from,to,depth,closed]=span;
      total+=to-from+1;
      if(![from,to,depth].every(Number.isInteger)||from<0||to>=end||to<from||depth<1||depth>7||
         typeof closed!=='boolean'||total>7*end)throw Error('Invalid group size or depth.');
    }
  }
}
function outlineIntervals(levels,closed=()=>false){
  const ids=Array.from(levels.keys()).sort((a,b)=>a-b);
  const out=[],open=[];
  let last=-2;
  function finish(depth){
    while(open.length>depth){
      const n=open.length,from=open.pop();
      out.push([from,last,n,closed(from,last,n)]);
    }
  }
  for(const i of ids){
    if(i!==last+1)finish(0);
    const depth=levels.get(i);
    finish(depth);
    while(open.length<depth)open.push(i);
    last=i;
  }
  finish(0);return out.sort((a,b)=>a[0]-b[0]||a[2]-b[2]);
}
function outlineLevels(groups){
  const levels=new Map();
  for(const [l,r,n] of groups)for(let i=l;i<=r;i++)levels.set(i,Math.max(n,levels.get(i)||0));
  return levels;
}
function hiddenAxis(s,axis){
  const manual=s[axis==='x'?'hiddenCols':'hiddenRows'],groups=outlineGroups(s,axis);
  if(!groups.some(g=>g[3]))return manual;
  const ids=new Set(manual);
  for(const [l,r,,closed] of groups)if(closed)for(let i=l;i<=r;i++)ids.add(i);
  return Array.from(ids).sort((a,b)=>a-b);
}
function storeGroups(s,axis,groups){
  const key=outlineKey(axis);
  if(groups.length)(s.outline??={})[key]=groups;
  else if(s.outline)delete s.outline[key];
}
function shiftOutline(s,horizontal,shiftRange){
  const axis=horizontal?'x':'y',groups=outlineGroups(s,axis),spans=[];
  for(const [l,r,depth,closed] of groups){
    const a=shiftRange(horizontal?[l,0,r,0]:[0,l,0,r]);
    if(a)spans.push([a[horizontal?0:1],a[horizontal?2:3],depth,closed]);
  }
  storeGroups(s,axis,spans);
}
function groupDelta(s,axis,from,to,delta){
  if(to-from>=blockLimit)throw Error('Group at most 250,000 rows or columns at once.');
  const old=outlineGroups(s,axis),levels=outlineLevels(old);
  if(delta<0&&to===from&&!levels.get(from)){
    const adjacent=old.findLast(g=>outlineSummary(s.outline,axis,g)===from);
    if(adjacent)[from,to]=adjacent;
  }
  let changed=false;
  for(let i=from;i<=to;i++){
    const depth=(levels.get(i)||0)+delta;
    if(depth>7)throw Error('Excel supports eight outline levels including the summary.');
    if(depth<0)continue;
    if(depth===0)levels.delete(i);else levels.set(i,depth);
    changed=true;
  }
  if(!changed)throw Error('Select grouped rows or columns.');
  const closed=new Set(old.filter(g=>g[3]).map(g=>g[0]+':'+g[1]));
  storeGroups(s,axis,outlineIntervals(levels,(l,r)=>closed.has(l+':'+r)));
}
function groupSelection(axis,remove=false){
  const area=rect(),j=axis==='x'?0:1;
  change(()=>groupDelta(current(),axis,area[j],area[j+2],remove?-1:1));
}
function outlineChange(axis,update){
  const s=current(),groups=outlineGroups(s,axis),limit=outlineLimit(axis);
  if(!groups.length)return;
  change(()=>{
    storeGroups(s,axis,groups.map((g,i)=>[g[0],g[1],g[2],update(g,i)]));
    const hidden=new Set(hiddenAxis(s,axis));
    if(hidden.has(a[axis])){
      let n=a[axis];
      while(n<limit&&hidden.has(n))n++;
      if(n===limit){
        n=a[axis];while(n>=0&&hidden.has(n))n--;
      }
      if(n<0)throw Error('Keep at least one visible heading.');
      a[axis]=n;b={...a};
    }
  });
  revealCell(a.x,a.y);
}
function outlineLevel(axis,n){outlineChange(axis,g=>g[2]>=n)}
function outlineToggle(axis,group){outlineChange(axis,g=>g===group?!g[3]:g[3])}
function outlineVisible(){
  const s=current();return !!(s.outline?.rows?.length||s.outline?.columns?.length);
}
function toggleOutlineSymbols(){
  if(outlineVisible())change(()=>{current().outline.hidden=!current().outline.hidden},true);
}
