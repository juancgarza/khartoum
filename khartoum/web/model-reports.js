"use strict";
// A Power Pivot cache describes the axes, not the fact rows. Read only
// label dictionaries and pivot definitions here. The values on the saved
// worksheet are deliberately never read, even when its numbers look valid.
function readModelReports(files,wb,rels){
  const reports=[],paths=new Map(),caches=new Map(),seen=new Set(),sliced=new Set();
  // A saved list of visible members alone cannot express a slicer's filter
  // context. Keep the columns available, but don't offer a misleading total.
  for(const r of rels.values()){
    if(r.external||!['slicerCache','timelineCache'].includes(r.type))continue;
    const root=xmlPart(files,r.target).documentElement;
    const selections=descendants(firstTag(root,'olap'),'selection');
    if(selections.length===1&&attr(selections[0],'n')===attr(root,'sourceName')+'.[All]')continue;
    for(const item of descendants(root,'pivotTable'))
      sliced.add(attr(item,'tabId')+'!'+attr(item,'name'));
  }
  const conn=Array.from(rels.values()).find(r=>!r.external&&r.type==='connections');
  if(!conn||!files[conn.target])return reports;
  const ids=new Set(descendants(xmlPart(files,conn.target),'connection')
    .filter(n=>attr(n,'type')==='5'&&attr(n,'name')==='ThisWorkbookDataModel').map(n=>attr(n,'id')));
  if(!ids.size)return reports;
  for(const n of childrenNamed(child(wb.documentElement,'pivotCaches'),'pivotCache')){
    const rel=rels.get(relAttr(n));
    if(rel?.type==='pivotCacheDefinition'&&!rel.external)paths.set(attr(n,'cacheId'),rel.target);
  }
  const formats=new Map(descendants(xmlPart(files,'xl/styles.xml',false),'numFmt').map(n=>[+attr(n,'numFmtId'),attr(n,'formatCode')]));
  function cacheFor(path){
    const root=xmlPart(files,path).documentElement,src=child(root,'cacheSource');
    if(attr(src,'type')!=='external'||!ids.has(attr(src,'connectionId')))return;
    const fields=childrenNamed(child(root,'cacheFields'),'cacheField').map(n=>({
      field:readExcelString(attr(n,'name')),shared:child(n,'sharedItems')
    }));
    if(fields.length>maxCols)return;
    return {fields,source:{},groups:[],calculated:[]};
  }
  for(const node of childrenNamed(child(wb.documentElement,'sheets'),'sheet')){
    const parent=rels.get(relAttr(node));
    if(parent?.type!=='worksheet'||parent.external)continue;
    for(const rel of relationships(files,parent.target).values()){
      if(rel.type!=='pivotTable'||rel.external||seen.has(rel.target)||seen.size>=256)continue;
      seen.add(rel.target);
      try{
        const part=xmlPart(files,rel.target),root=part.documentElement,path=paths.get(attr(root,'cacheId'));
        if(sliced.has(attr(node,'sheetId')+'!'+attr(root,'name')))continue;
        if(!path||child(root,'filters')||child(root,'pageFields')||descendants(root,'item').some(n=>flag(n,'h')))continue;
        if(!caches.has(path))caches.set(path,cacheFor(path));
        const cache=caches.get(path);
        if(!cache)continue;
        const v=readPivotView(part,cache,{rows:[],styles:{}});
        if(!v||v.filterOnly||v.fieldFilters||v.rows.length*v.cols.length>blockLimit)continue;
        if(v.values.length>1&&[...v.rows,...v.cols].every(r=>!(r.measure>0)))continue;
        const info=childrenNamed(child(root,'dataFields'),'dataField');
        for(const [i,m] of v.values.entries()){
          const id=+attr(info[i],'numFmtId'),fmt=formats.get(id)||Codec.SSF._table[id];
          m.caption=readExcelString(attr(info[i],'name'));
          if(fmt&&fmt!=='General'&&fmt.length<=255)m.format=fmt;
        }
        reports.push({sheet:readExcelString(attr(node,'name')),path:parent.target,view:v});
      }catch{} // An unsupported pivot should not make saved table data unusable.
    }
  }
  return reports;
}
function modelParts(name){
  const parts=Array.from(name.matchAll(/\[(?:[^\]]|\]\])+\]/gu),m=>m[0].slice(1,-1).replaceAll(']]',']'));
  return parts.map(mdxQuote).join('.')===name?parts:[];
}
function storageReports(catalog,state,primary){
  if(!catalog.reports?.length)return [];
  const {data,tables}=storageSchema(catalog,state,primary,true),list=[];
  for(const report of catalog.reports){
    const {view}=report,fields=new Map(),metrics=new Map();
    const axes=[...view.rowFields,...view.colFields];
    for(const name of axes){
      const p=modelParts(name),table=tables.get(p[0]?.toUpperCase());
      if(!table||!p[1]||p.length>3||p[2]&&p[2]!==p[1])continue;
      const path=modelPath(data,table.name);
      if(!path)continue;
      const column=table.columns.find(c=>c.name.toUpperCase()===p[1].toUpperCase());
      if(column)fields.set(name,{table:table.name,field:column.name,path});
    }
    if(fields.size!==axes.length)continue;
    for(const orig of view.values){
      if(orig.show!=='normal')continue;
      const p=modelParts(orig.field);
      if(p.length!==2||p[0].toUpperCase()!=='MEASURES')continue;
      const m=data.measures.find(m=>m.name.toUpperCase()===p[1].toUpperCase());
      if(m)metrics.set(orig,m.name);
    }
    if(!metrics.size)continue;
    // A partially translatable report must drop entire rows or columns for
    // unavailable measures. Never leave ambiguous blanks in their place.
    const visible=entry=>entry.measure!==-1&&(!entry.measure||metrics.has(view.values[entry.measure-1]));
    const rows=view.rows.map((_,i)=>i).filter(i=>visible(view.rows[i]));
    const cols=view.cols.map((_,i)=>i).filter(i=>visible(view.cols[i]));
    if(rows.length&&cols.length)list.push({...report,primary,fields,metrics,rows,cols});
  }
  return list;
}
function selectStorageReport(catalog,state,report){
  const chosen=new Map(state.map(s=>[s.table.name,s.fields]));
  for(const {table,field,path} of report.fields.values()){
    chosen.get(table).add(field);
    for(const l of path){chosen.get(l.from||report.primary).add(l.field);chosen.get(l.table).add(l.key)}
  }
  for(const name of new Set(report.metrics.values()))selectStorageMeasure(catalog,state,report.primary,name);
}
function validateStorageReport(report,state,data){
  const fail=()=>{throw Error('Select the report again to include its columns, full tables and relationships.')};
  if(data.table!==report.primary)fail();
  const used=new Map(state.map(s=>[s.table.name,s]));
  for(const {table,field,path} of report.fields.values()){
    for(const p of path)if(!data.links.some(l=>l.from===p.from&&l.field===p.field&&l.table===p.table&&l.key===p.key))fail();
    if(!used.get(table)?.fields.has(field))fail();
  }
  for(const name of report.metrics.values())if(!data.measures.some(m=>m.name===name))fail();
  if(state.some(s=>s.fields.size&&s.count!==s.table.count))fail();
}
function restoredModelValue(data,plans,source,report,names,hit){
  const args=[modelConnection],mask=[],fields=[];
  function arg(text){
    if(Array.from(text).length>255)throw Error('One of the report labels exceeds the Excel formula argument limit.');
    args.push(excelString(text));
  }
  const metric=data.measures.find(m=>m.name===report.metrics.get(hit.measure));
  if(!metric)throw Error('A report measure could not be matched.');
  arg('[Measures].'+mdxQuote(metric.name));
  for(const item of hit.items){
    const axis=report.fields.get(item.field);
    const table=names.get(axis.table),field=axis.field;
    arg(mdxQuote(table)+'.'+mdxQuote(field)+'.&'+mdxQuote(item.value));
    const labels=modelKeys(data,{table,field}).labels;
    const criterion=item.numeric||item.logical?item.value:excelString(item.value||'(blank)');
    mask.push('('+labels+'='+criterion+')');
    fields.push({table,field,criterion});
  }
  const reduction=modelReduction(data,metric,!!mask.length,plans,source,fields);
  const fallback=!mask.length?reduction:'LET(khLabels,--('+mask.join('*')+'),khMember,1,IF(SUM(khLabels),'+reduction+',""))';
  const value='=IFERROR(CUBEVALUE('+args.join(',')+'),'+fallback+')';
  if(value.length>8192)throw Error('The equivalent worksheet formula exceeds Excel’s formula length limit.');
  return value;
}
function restoredModelSheet(plan,source,plans){
  const {report,data,names}=plan,{view,fields,metrics,rows,cols}=report;
  const onRows=view.rows.some(r=>r.measure>0);
  const left=Math.max(1,view.rowFields.length+Number(onRows)),top=Math.max(1,view.colFields.length+Number(!onRows));
  const base=uniqueName(view.name),used=source.sheets.map(s=>s.name.toUpperCase());
  let name=base;
  for(let i=2;used.includes(name.toUpperCase());i++)name=base.slice(0,22)+' '+i;
  const out=sheet(name,seq(rows.length+top).map(()=>[]));
  out.freezeRows=top;out.freezeCols=left;out.tabColor='#ae1730';out.widths={};out.heights={};
  const heading={bold:true,bg:'#a81532',color:'#ffffff'},total={bold:true,bg:'#3e1a23',color:'#ffffff'};
  const subtotal={bold:true,bg:'#fae9ec',color:'#741124'};
  function label(x,y,text,style){
    out.rows[y][x]=excelLiteral(text);
    out.widths[x]=Math.max(out.widths[x]||126,Math.min(350,Math.ceil(22+text.length*8.2)));
    out.styles[ref(x,y)]={...style};
  }
  const caption=m=>m.caption||metrics.get(m);
  for(let y=0;y<top;y++){
    out.heights[y]=31;
    for(let x=0;x<left;x++)label(x,y,'',heading);
    if(y<view.colFields.length)label(left-1,y,fields.get(view.colFields[y]).field,heading);
  }
  for(let x=0;x<left;x++)label(x,top-1,fields.get(view.rowFields[x])?.field||(onRows?'Measure':view.name),heading);
  for(const [j,idx] of cols.entries()){
    const c=view.cols[idx];
    for(let y=0;y<top;y++)label(left+j,y,!onRows&&y===top-1?caption(view.values[(c.measure||1)-1]):
      c.items[y]?.label||(!y?'Grand total':''),heading);
  }
  let chars=0;
  for(const [i,idx] of rows.entries()){
    const r=view.rows[idx],y=top+i;
    const style=!r.items.length?total:r.items.length<view.rowFields.length?subtotal:{bg:i%2?'#fff7f8':'#ffffff',color:'#30151d'};
    for(let x=0;x<left;x++)label(x,y,onRows&&x===left-1?caption(view.values[r.measure-1]):
      r.items[x]?.label||(!x?'Grand total':''),style);
    for(const [j,k] of cols.entries()){
      const hit=pivotIntersection(view,view.first[0]+k,view.first[1]+idx);
      const value=restoredModelValue(data,plans,source,report,names,hit);
      if((chars+=value.length)>8000000)throw Error('Choose a smaller report or import just its tables.');
      out.rows[y][left+j]=value;
      const st={...style};
      const fmt=data.measures.find(m=>m.name===metrics.get(hit.measure))?.format||hit.measure.format;
      if(fmt)st.numFmt=fmt;
      if(Object.keys(st).length)out.styles[ref(left+j,y)]=st;
    }
  }
  return out;
}
