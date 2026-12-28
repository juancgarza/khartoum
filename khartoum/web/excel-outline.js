"use strict";
function readExcelOutline(s,xml){
  const root=xml.documentElement,settings=child(child(root,'sheetPr'),'outlinePr');
  const view=firstTag(xml,'sheetView'),outline={};
  const disabled=(node,k)=>node?.hasAttribute(k)&&!flag(node,k);
  if(disabled(settings,'summaryBelow'))outline.above=true;
  if(disabled(settings,'summaryRight'))outline.left=true;
  if(disabled(settings,'showOutlineSymbols')||disabled(view,'showOutlineSymbols'))outline.hidden=true;
  if(flag(settings,'applyStyles'))outline.applyStyles=true;
  for(const axis of ['x','y']){
    const horizontal=axis==='x',limit=outlineLimit(axis),levels=new Map(),collapsed=new Set();
    const key=horizontal?'hiddenCols':'hiddenRows';
    const elements=horizontal?childrenNamed(child(root,'cols'),'col'):childrenNamed(child(root,'sheetData'),'row');
    for(const el of elements){
      const level=+attr(el,'outlineLevel'),closed=flag(el,'collapsed');
      if(!level&&!closed)continue;
      const first=+attr(el,horizontal?'min':'r')-1,last=horizontal?+attr(el,'max')-1:first;
      if(!Number.isInteger(first)||!Number.isInteger(last)||first<0||last>=limit)continue;
      for(let i=first;i<=last;i++){
        if(level>0&&level<=7&&Number.isInteger(level))levels.set(i,level);
        if(closed)collapsed.add(i);
      }
    }
    if(!levels.size)continue;
    const manual=new Set(s[key]),before=outlineBefore(outline,axis);
    const spans=outlineIntervals(levels,(l,r)=>collapsed.has(before?l-1:r+1));
    for(const [l,r,,closed] of spans)if(closed)for(let i=l;i<=r;i++)manual.delete(i);
    if(s[key])s[key]=Array.from(manual);
    outline[outlineKey(axis)]=spans;
  }
  if(Object.keys(outline).length)s.outline=outline;
}
function excelOutlineAxis(s,axis){
  const groups=outlineGroups(s,axis),limit=outlineLimit(axis),levels=outlineLevels(groups);
  const markers=new Set(),ids=new Set(levels.keys());
  for(const g of groups)if(g[3]){
    const i=outlineSummary(s.outline,axis,g);
    if(i>=0&&i<limit){markers.add(i);ids.add(i)}
  }
  return {levels,markers,ids};
}
function writeExcelOutline({s,xml}){
  if(!s.outline)return;
  const pr=firstTag(xml,'sheetPr')||sheetTag(xml,'sheetPr'),fmt=firstTag(xml,'sheetFormatPr')||sheetTag(xml,'sheetFormatPr');
  const props=xmlChild(pr,'outlinePr',{summaryBelow:s.outline.above?0:1,summaryRight:s.outline.left?0:1,
    applyStyles:s.outline.applyStyles?1:null,showOutlineSymbols:s.outline.hidden?0:1});
  if(child(pr,'pageSetUpPr'))pr.insertBefore(props,child(pr,'pageSetUpPr'));
  for(const axis of ['x','y']){
    const depth=outlineGroups(s,axis).reduce((d,g)=>Math.max(g[2],d),0);
    if(depth)fmt.setAttribute(axis==='x'?'outlineLevelCol':'outlineLevelRow',String(depth));
  }
  if(s.outline.hidden)firstTag(xml,'sheetView').setAttribute('showOutlineSymbols','0');
}
