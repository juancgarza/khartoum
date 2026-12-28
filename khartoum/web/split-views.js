'use strict';
// Distances are SpreadsheetML twips, measured before zoom. The first visible
// cells in two opposite corners identify both independent rows and columns.
const splitTwips=15;
function paneNames(p){
  return ['topLeft',...(p.x?['topRight']:[]),...(p.y?['bottomLeft']:[]),...(p.x&&p.y?['bottomRight']:[])];
}
function paneSides(name){return [name.endsWith('Right'),name.startsWith('bottom')]}
function paneOrigin(p,name){
  return paneSides(name).map((far,k)=>(far?p.bottomRight:p.topLeft)[k]);
}
function initialGridPoint(s){
  const p=s.split;
  if(p){
    const [x,y]=p.cells[p.active];
    if(selectableCell(s,x,y))return {x,y};
  }
  return {x:0,y:0};
}
function validateSplit(s){
  const p=s.split;
  if(p==null)return;
  const ok=v=>{if(!v)throw Error('Invalid split panes.')};
  const point=v=>Array.isArray(v)&&v.length===2&&v.every((n,k)=>Number.isInteger(n)&&n>=0&&n<(k?maxRows:maxCols));
  ok(!s.chartSheet&&!s.freeze&&!s.freezeCols&&!s.freezeRows);
  ok([p.x,p.y].every(v=>Number.isFinite(v)&&v>=0&&v<=2147483647)&&(p.x||p.y));
  ok(point(p.topLeft)&&point(p.bottomRight));
  const names=paneNames(p);
  ok(names.includes(p.active)&&p.cells&&Object.keys(p.cells).length===names.length);
  for(const name of names)ok(point(p.cells[name]));
}
function readSplit(node,pane){
  const x=+attr(pane,'xSplit')||0,y=+attr(pane,'ySplit')||0;
  if(!pane||!x&&!y||!['','split'].includes(attr(pane,'state')))return;
  const point=addr=>isA1Address(addr)?position(addr.replaceAll('$','').toUpperCase()):null;
  const topLeft=point(attr(node,'topLeftCell'))||[0,0];
  const bottomRight=point(attr(pane,'topLeftCell'))||[...topLeft];
  for(const [k,size] of [x,y].entries())if(!size)topLeft[k]=bottomRight[k];
  const p={x,y,topLeft,bottomRight,active:attr(pane,'activePane')||'topLeft',cells:{}};
  const names=paneNames(p);
  if(!names.includes(p.active))p.active=names.at(-1);
  for(const name of names)p.cells[name]=paneOrigin(p,name);
  for(const sel of childrenNamed(node,'selection')){
    const name=attr(sel,'pane')||'topLeft';
    const at=point(attr(sel,'activeCell'))||point(attr(sel,'sqref').split(/[ :]/)[0]);
    if(names.includes(name)&&at)p.cells[name]=at;
  }
  validateSplit({split:p});
  return p;
}
function writeSplit(node,p,selection){
  node.setAttribute('topLeftCell',ref(...p.topLeft));
  xmlChild(node,'pane',{xSplit:p.x||null,ySplit:p.y||null,topLeftCell:ref(...p.bottomRight),activePane:p.active,state:'split'});
  // CT_CustomSheetView allows one selection. CT_SheetView allows one per pane.
  for(const pane of node.localName==='customSheetView'?[p.active]:paneNames(p)){
    const current=pane===p.active&&selection;
    const at=current?current.cell:p.cells[pane],activeCell=ref(...at);
    const ranges=current?.ranges;
    const index=ranges?.findIndex(r=>inRect(...at,r));
    xmlChild(node,'selection',{pane,activeCell,activeCellId:index>0?index:null,
      sqref:ranges?ranges.map(r=>selectionAddress(r)).join(' '):activeCell});
  }
}
function shiftSplit(p,move){
  if(!p)return;
  move(p.topLeft);move(p.bottomRight);
  for(const pt of Object.values(p.cells))move(pt);
}
