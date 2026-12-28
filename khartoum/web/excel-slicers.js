"use strict";
// Excel joins shapes by name, caches by name, reports by sheetId and name,
// table columns by id, and pivot items by index in a shared dictionary.
// Resolve those identities on input. Retain only worksheet-backed filters.
function readSliceCache(root,next,meta,pivots,groups){
  const name=attr(root,'name'),label=readExcelString(attr(root,'sourceName'));
  const timeline=root.localName==='timelineCacheDefinition';
  if(!validColumnName(name)||!validColumnName(label))return;
  const table=firstTag(root,'tableSlicerCache');
  if(!timeline&&table){
    const source=meta.map(t=>t.tables.get(attr(table,'tableId'))).find(Boolean);
    const label=source?.fields.get(attr(table,'column'));
    if(!label)return;
    return {name,table:source.table.name,field:label,descending:attr(table,'sortOrder')==='descending'};
  }
  const state=timeline?child(root,'state'):child(child(root,'data'),'tabular');
  if(!state)return;
  const cache=pivots.find(c=>c.slicerId===attr(state,'pivotCacheId'));
  if(!cache)return;
  const key=pivotSourceKey(cache.source);
  const field=cache.heading&&sliceKey(label)===sliceKey(cache.heading.before)?cache.heading.name:label;
  const col=cache.fields.find(f=>sliceKey(f.field)===sliceKey(field));
  const group=!timeline&&cache.groups.find(g=>sliceKey(g.name)===sliceKey(field));
  const shared=group?child(col?.group,'groupItems'):col?.shared;
  const reports=[];
  for(const report of childrenNamed(child(root,'pivotTables'),'pivotTable')){
    const s=next.sheets[meta.findIndex(t=>t.id===attr(report,'tabId'))];
    const view=s?.pivotViews?.find(v=>v.name===attr(report,'name')&&!v.filterOnly);
    if(view&&pivotSourceKey(view.source)===key)reports.push({sheet:s.name,name:view.name});
  }
  if(!reports.length||reports.length>512)return;
  const out={name,field,reports,timeline};
  if(timeline){
    const sel=child(state,'selection');
    if(sel){
      const days=['startDate','endDate'].map(k=>excelDate(attr(sel,k).slice(0,10),!!next.date1904));
      if(!days.every(n=>Number.isInteger(n)&&n>=1&&n<=2958466)||days[1]<=days[0])return;
      out.range=days;
    }
  }else{
    out.descending=attr(state,'sortOrder')==='descending';
    const choices=childrenNamed(child(state,'items'),'i');
    const selected=choices.filter(i=>flag(i,'s'));
    if(selected.length&&selected.length!==choices.length){
      if(selected.length>10000)return;
      out.items=selected.map(i=>{
        const node=shared?.children[+attr(i,'x')];
        const {value,numeric}=excelPivotKey(node,!!next.date1904);
        return {value,numeric,logical:node.localName==='b',...(group?{groupId:+attr(i,'x')-1}:{})};
      });
    }
  }
  if(group)groups?.set(out,group);
  return out;
}
function readExcelSlicers(files,next,meta,rels,pivots,warnings){
  const caches=new Map(),used=new Set(),groups=new Map();
  for(const rel of rels.values()){
    if(!['slicerCache','timelineCache'].includes(rel.type))continue;
    try{
      const c=!rel.external&&readSliceCache(xmlPart(files,rel.target).documentElement,next,meta,pivots,groups);
      if(!c||caches.size===256)throw Error();
      caches.set(c.name,c);
    }catch{warnings.add('external or unsupported slicer caches')}
  }
  for(const [i,tab] of meta.entries())for(const rel of tab.rels.values()){
    if(!['slicer','timeline'].includes(rel.type))continue;
    const s=next.sheets[i],type=rel.type;
    try{
      if(rel.external)throw Error();
      const root=xmlPart(files,rel.target).documentElement;
      for(const obj of childrenNamed(root,type)){
        const name=attr(obj,'name'),caption=attr(obj,'caption')||name;
        const cache=attr(obj,'cache'),c=caches.get(cache),shape=tab.shapes.get(name);
        if(!c||!shape||!validColumnName(caption)||!validColumnName(name)||s.slicers?.length>=128||
           !!c.timeline!==(type==='timeline')){warnings.add('unavailable slicers');continue}
        const {x,y,dx,dy,width,height}=shape;
        if(![x,y,dx,dy,width,height].every(Number.isInteger)||x<0||x>=maxCols||y<0||y>=maxRows||
          Math.abs(dx)>32768||Math.abs(dy)>32768){warnings.add('slicer positions');continue}
        const level=Math.max(0,Math.min(3,parseInt(attr(obj,'level')||'2',10)||0));
        const columns=Math.max(1,Math.min(20,parseInt(attr(obj,'columnCount'),10)||1));
        (s.slicers??=[]).push({name,cache,caption,x,y,dx,dy,columns,level,
          width:Math.max(112,Math.min(width,4096)),height:Math.max(84,Math.min(height,4096))});
        used.add(cache);
      }
    }catch{warnings.add('unsupported slicer parts')}
  }
  if(!used.size)return;
  next.slicerCaches=Array.from(used,name=>caches.get(name));
  // A grouped field may occur only in slicers. Include it in the
  // connected reports so refresh and drill-down see the same calendar.
  for(const c of next.slicerCaches){
    const g=groups.get(c);
    if(!g)continue;
    for(const t of c.reports){
      const {view}=sliceReport(t,next);
      if(view.groups?.some(v=>sliceKey(v.name)===sliceKey(g.name)))continue;
      if(view.groups?.length>=32){warnings.add('more than 32 PivotTable group levels');continue}
      (view.groups??=[]).push(structuredClone(g));
    }
  }
  next.names=next.names.filter(n=>!(used.has(n.name)&&n.formula==='#N/A'));
}
