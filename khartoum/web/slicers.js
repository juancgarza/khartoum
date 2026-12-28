"use strict";
// A cache describes one selection. Several controls may display it. Reports
// are keyed by sheet and name so copies on different worksheets stay distinct.
const sliceKey=text=>text.toUpperCase();
const sliceTarget=(a,b)=>a.sheet===b.sheet&&a.name===b.name;
function sliceCache(view,source=book){
  return source.slicerCaches?.find(c=>c.name===view.cache);
}
function sliceReports(source=book){
  return source.sheets.flatMap(s=>(s.pivotViews||[]).filter(v=>!v.filterOnly).map(view=>({sheet:s.name,name:view.name,view,s})));
}
function sliceReport(target,source=book){
  const tab=source.sheets.find(s=>s.name===target.sheet),view=tab?.pivotViews?.find(v=>v.name===target.name);
  if(!view||view.filterOnly)throw Error('The connected PivotTable is no longer available.');
  return {tab,view};
}
function sliceReportFilters(view){
  if(!book.slicerCaches?.length||!view)return [];
  const sheet=book.sheets.find(s=>s.pivotViews?.includes(view))?.name;
  return book.slicerCaches.filter(c=>c.reports?.some(r=>r.sheet===sheet&&r.name===view.name)&&(c.range||c.items?.length));
}
function sliceData(cache){
  if(cache.table){
    const target=tableByName(cache.table);
    if(!target)throw Error('The source table is unavailable.');
    const {i,table}=target,s=book.sheets[i],range=tableBody(table);
    const field=key=>{
      const j=table.columns.findIndex(c=>c.name.toUpperCase()===key.toUpperCase());
      if(j<0)throw Error('Choose a field that exists in this table.');
      return range[0]+j;
    };
    const cell=(x,y)=>model.getCell(i,y+1,x+1);
    return {i,table,s,range,field,cell,headings:table.columns.map(c=>c.name)};
  }
  return pivotSource(sliceReport(cache.reports[0]).view);
}
function validateSlicers(next){
  const caches=next.slicerCaches||[],names=new Set();
  const check=test=>{if(!test)throw Error('Invalid slicer or timeline configuration.')};
  check(Array.isArray(caches)&&caches.length<=256);
  for(const cache of caches){
    check(cache&&validColumnName(cache.name)&&validColumnName(cache.field)&&!names.has(cache.name));
    names.add(cache.name);
    if(cache.table){
      const t=typeof cache.table==='string'&&tableByName(cache.table,next)?.table;
      check(!cache.timeline&&t&&t.columns.some(c=>c.name===cache.field)&&!cache.reports);
    }else{
      check(Array.isArray(cache.reports)&&cache.reports.length&&cache.reports.length<=512);
      const ids=new Set();
      for(const target of cache.reports)ids.add(pivotSourceKey(sliceReport(target,next).view.source));
      check(ids.size===1);
    }
    if(cache.items)check(!cache.timeline&&Array.isArray(cache.items)&&cache.items.length<=10000&&cache.items.every(c=>
      typeof c?.value==='string'&&c.value.length<=32767&&
      (c.groupId==null||Number.isInteger(c.groupId)&&c.groupId>=-1&&c.groupId<=10001)&&(!c.numeric||numeric(c.value))&&(!c.logical||/^(TRUE|FALSE)$/.test(c.value))));
    if(cache.range)check(cache.timeline&&Array.isArray(cache.range)&&cache.range.length===2&&
      cache.range.every(n=>Number.isInteger(n)&&n>=0&&n<=2958466)&&cache.range[0]<cache.range[1]);
  }
  for(const s of next.sheets){
    if(!s.slicers)continue;
    check(Array.isArray(s.slicers)&&s.slicers.length<=128);
    for(const v of s.slicers){
      check(v&&names.has(v.cache)&&validColumnName(v.name)&&validColumnName(v.caption)&&
        [v.x,v.y,v.dx,v.dy,v.width,v.height,v.columns,v.level].every(Number.isInteger)&&
        v.x>=0&&v.x<maxCols&&v.y>=0&&v.y<maxRows&&Math.abs(v.dx)<=32768&&Math.abs(v.dy)<=32768&&
        v.width>=112&&v.height>=84&&v.width<=4096&&v.height<=4096&&v.columns>0&&v.columns<=20&&v.level>=0&&v.level<=3);
    }
  }
}
function sliceTests(source,filters){
  return filters.map(c=>{
    const x=source.field(c.field);
    if(c.range){
      const [a,b]=c.range;
      return y=>{const v=source.cell(x,y);return v?.type===1&&+v.text>=a&&+v.text<b};
    }
    const include=new Set(c.items.map(item=>sliceKey(item.value)));
    return y=>include.has(sliceKey(source.cell(x,y)?.text||''));
  });
}
function sliceMask(cache,range){
  if(cache.range)return '(ISNUMBER('+range+')*('+range+'>='+cache.range[0]+')*('+range+'<'+cache.range[1]+'))';
  const items=cache.items.map(c=>c.numeric||c.logical?c.value:excelString(c.value));
  if(items.length===1)return '('+range+'='+items[0]+')';
  return 'ISNUMBER(XMATCH('+range+',{'+items.join(';')+'},0))';
}
function sliceItems(cache){
  const source=sliceData(cache),{i,table,s,cell,field}=source,x=field(cache.field);
  const [,start,,end]=table?tableBody(table):source.range,first=start+Number(!table);
  const map=new Map(),chosen=new Set((cache.items||[]).map(v=>sliceKey(v.value)));
  const tableMode=!!cache.table;
  const checks=[];
  let own;
  if(tableMode){
    const rows=table.filters?.length?seq(Math.max(0,end-first+1)).map(j=>j+first):[];
    for(const f of table.filters||[]){
      const test=filterPredicate(model,s,i,rows,f);
      if(f.x===x)own=test;else checks.push(test);
    }
  }else{
    const {view}=sliceReport(cache.reports[0]);
    checks.push(...sliceTests(source,sliceReportFilters(view).filter(c=>c!==cache)));
    for(const p of view.pages){
      const j=field(p.field);checks.push(y=>sliceKey(cell(j,y)?.text||'')===sliceKey(p.value));
    }
  }
  let lo=Infinity,hi=-Infinity;
  for(let y=first;y<=end;y++){
    const c=cell(x,y),value=c?.text||'',key=sliceKey(value);
    if(cache.timeline){
      if(c?.type!==1||+value<1||+value>=2958466)continue;
      lo=Math.min(lo,Math.floor(+value));hi=Math.max(hi,Math.floor(+value));
    }
    const enabled=checks.every(test=>test(y));
    if(cache.timeline)continue;
    if(map.has(key)){if(enabled)map.get(key).enabled=true;continue}
    if(map.size===10000)throw Error('Choose a field with up to 10,000 distinct items.');
    const label=c?.groupId!=null?value:renderedValue(value,c?.type===1?+value:null,s.styles[ref(x,y)]||{})||value;
    const selected=own?own(y):cache.range?c.type===1&&+value>=cache.range[0]&&+value<cache.range[1]:!chosen.size||chosen.has(key);
    map.set(key,{value,label:label||'(blank)',numeric:c?.type===1,logical:c?.type===4,selected,enabled,
      ...(c?.groupId!=null?{groupId:c.groupId}:{})});
  }
  const collator=new Intl.Collator('en',{numeric:true,sensitivity:'base'});
  const items=Array.from(map.values());
  items.sort((a,b)=>!a.value||!b.value?Number(!a.value)-Number(!b.value):
    a.groupId!=null&&b.groupId!=null?a.groupId-b.groupId:
    a.numeric&&b.numeric?+a.value-+b.value:collator.compare(a.label,b.label));
  if(cache.descending)items.reverse();
  return {items,lo,hi,active:!!(chosen.size||own||cache.range)};
}

function refreshSliceReports(targets){
  const visited=new Set();
  for(const target of targets||[]){
    const {tab,view}=sliceReport(target);
    const key=JSON.stringify([target.sheet,target.name]);
    if(visited.has(key))continue;
    visited.add(key);
    requireAction(tab,'pivotTables');
    const layout=buildPivotLayout(pivotOptions(view),view);
    replacePivot(tab,layout,view);
  }
}
function setSliceSelection(cache,items,range){
  if(cache.table){
    const {s,table,field}=sliceData(cache),x=field(cache.field);
    requireAction(s,'autoFilter');
    delete s.savedFilterRows;
    table.filters=(table.filters||[]).filter(f=>f.x!==x);
    if(items?.length)table.filters.push({x,include:items.map(c=>c.numeric?c.value:c.label&&c.value?c.label:c.value)});
    return;
  }
  delete cache.items;delete cache.range;
  if(range)cache.range=range;
  else if(items?.length)cache.items=items.map(({value,numeric,logical,groupId})=>({value,numeric,logical,...(groupId!=null?{groupId}:{})}));
  refreshSliceReports(cache.reports);
}
function pruneSlicers(){
  if(!book.slicerCaches)return;
  const controls=new Set(book.sheets.flatMap(s=>(s.slicers||[]).map(v=>v.cache)));
  const keep=new Set();
  book.slicerCaches=book.slicerCaches.filter(c=>{
    if(!controls.has(c.name))return false;
    if(c.table){
      if(!tableByName(c.table)?.table.columns.some(field=>field.name===c.field))return false;
    }else{
      c.reports=c.reports.filter(t=>book.sheets.find(s=>s.name===t.sheet)?.pivotViews?.some(v=>v.name===t.name));
      if(!c.reports.length)return false;
    }
    keep.add(c.name);return true;
  });
  for(const s of book.sheets)if(s.slicers)s.slicers=s.slicers.filter(v=>keep.has(v.cache));
}
function renameSliceReport(tab,old,next){
  for(const c of book.slicerCaches||[])for(const r of c.reports||[]){
    if(r.sheet===tab&&r.name===old)r.name=next;
  }
}
function updateSliceTable(table,mode,next,heading){
  for(const c of book.slicerCaches||[]){
    if(c.table!==table.name&&!c.reports?.some(t=>sliceReport(t).view.source.table===table.name))continue;
    if(mode==='rename'&&c.table)c.table=next;
    if(mode==='column'&&c.field===heading){
      for(const s of book.sheets)for(const v of s.slicers||[])if(v.cache===c.name&&v.caption===heading)v.caption=next;
      c.field=next;
    }
    if(mode==='removeColumn'&&c.field===heading||mode==='remove'||c.table&&mode==='convert'){
      for(const s of book.sheets)if(s.slicers)s.slicers=s.slicers.filter(v=>v.cache!==c.name);
    }
  }
}
