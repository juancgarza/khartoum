"use strict";
const nsExcel15='http://schemas.microsoft.com/office/spreadsheetml/2010/11/main';
const nsMarkup='http://schemas.openxmlformats.org/markup-compatibility/2006';
const controlNamespaces={
  slicer:{ns:nsExcel14,prefix:'x14',year:2007,drawing:'http://schemas.microsoft.com/office/drawing/2010/slicer',
    sheet:['{A8765BA9-456A-4DAB-B4F3-ACF838C121DE}','slicerList','slicer'],
    book:['{BBE1A952-AA13-448E-AADC-164F8A28A991}','slicerCaches','slicerCache']},
  timeline:{ns:nsExcel15,prefix:'x15',year:2011,drawing:'http://schemas.microsoft.com/office/drawing/2012/timeslicer',
    sheet:['{7E03D99C-DC04-49D9-9315-930204A7B6E9}','timelineRefs','timelineRef'],
    book:['{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}','timelineCacheRefs','timelineCacheRef']}
};
function sliceElement(parent,ns,tag,attrs={}){
  const node=parent.ownerDocument.createElementNS(ns,tag);
  setAttributes(node,attrs);parent.append(node);return node;
}
function slicePart(ctx,kind,doc,index,workbook=false){
  const part=kind+(workbook?'Cache':''),path='xl/'+part+'s/'+part+index+'.xml';
  const {ns,prefix,year,sheet,book}=controlNamespaces[kind];
  const [uri,container,ref]=workbook?book:sheet;
  const {files,types,rels,xml}=ctx;
  savePart(files,path,doc);
  xmlChild(types.documentElement,'Override',{PartName:'/'+path,ContentType:'application/vnd.ms-excel.'+part+'+xml'});
  const id=addRelationship({rels},part,(workbook?'':'../')+path.slice(3));
  rels.documentElement.lastElementChild.setAttribute('Type','http://schemas.microsoft.com/office/'+year+'/relationships/'+part);
  const list=firstTag(xml,container)||sliceElement(excelExtension(xml,uri),ns,prefix+':'+container);
  sliceElement(list,ns,prefix+':'+ref).setAttributeNS(nsRel,'r:id',id);
}
function slicePredicate(c){
  if(c.range)return v=>['n','d'].includes(v.type)&&+v.value>=c.range[0]&&+v.value<c.range[1];
  const include=new Set(c.items?.map(i=>sliceKey(i.value)));
  return v=>!include.size||include.has(sliceKey(v.value));
}
function slicePivotFields(tab,view,cache){
  const out=new Map();
  for(const c of book.slicerCaches||[]){
    if(!c.reports?.some(t=>t.sheet===tab.name&&t.name===view.name))continue;
    const id=cache.lookup.get(sliceKey(c.field));
    if(id==null)continue;
    cache.slicerId=1000000000+cache.id;
    if(!out.has(id))out.set(id,[]);
    out.get(id).push(slicePredicate(c));
  }
  return out;
}
const timelineStamp=n=>n===2958466?'9999-12-31T23:59:59':groupDate(n)+'T00:00:00';
function writeSliceCaches(state,files,types,xml,rels){
  if(!book.slicerCaches?.length)return;
  const tables=book.sheets.flatMap(s=>s.tables||[]);
  let ordinary=0,dates=0;
  for(const c of book.slicerCaches){
    const kind=c.timeline?'timeline':'slicer';
    const doc=newDocument(kind+'CacheDefinition',controlNamespaces[kind].ns);
    const root=doc.documentElement;
    setAttributes(root,{name:c.name,sourceName:escapeExcelText(c.field)});
    const sortOrder=c.descending?'descending':null;
    if(c.table){
      const tableId=tables.findIndex(t=>t.name===c.table)+1;
      if(!tableId)continue;
      const column=tables[tableId-1].columns.findIndex(f=>f.name===c.field)+1;
      const ext=sliceElement(xmlChild(root,'extLst'),nsSheet,'x:ext',{uri:'{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}'});
      sliceElement(ext,nsExcel15,'x15:tableSlicerCache',{tableId,column,sortOrder});
    }else{
      const reports=c.reports.map(t=>sliceReport(t));
      const catalog=state.catalogs?.get(reports[0].view);
      if(reports.some(r=>state.catalogs?.get(r.view)!==catalog))
        throw Error('Use the same calculated field definitions in reports connected to one slicer.');
      const cache=state.caches.get(catalog);
      const column=cache?.columns[cache.lookup.get(sliceKey(c.field))];
      if(!cache?.slicerId||!column)throw Error('The selected PivotTable cannot be saved with its slicer.');
      const pivotCacheId=cache.slicerId,tabs=xmlChild(root,'pivotTables');
      for(const {tab,view} of reports){
        const name=state.reportNames.get(view);
        if(!name)throw Error('Remove the slicer connection to '+view.name+' before exporting.');
        xmlChild(tabs,'pivotTable',{tabId:book.sheets.indexOf(tab)+1,name});
      }
      if(c.timeline){
        const sel=xmlChild(root,'state',{minimalRefreshVersion:6,lastRefreshVersion:6,pivotCacheId,filterType:c.range?'dateBetween':'unknown'});
        const span=(tag,start,end)=>xmlChild(sel,tag,{startDate:timelineStamp(start),endDate:timelineStamp(end)});
        if(c.range)span('selection',...c.range);
        const {lo,hi}=sliceItems(c);
        if(!Number.isFinite(lo))throw Error('Choose a column with dates for the timeline.');
        span('bounds',timelineStart(timelinePeriod(lo,0),0),timelineStart(timelinePeriod(hi,0)+1,0));
      }else{
        const tabular=xmlChild(xmlChild(root,'data'),'tabular',{pivotCacheId,sortOrder});
        const shared=column.items,items=xmlChild(tabular,'items',{count:shared.length});
        const selected=slicePredicate(c),order=new Map(sliceItems(c).items.map((o,j)=>[sliceKey(o.value),j]));
        const rank=i=>order.get(sliceKey(shared[i].value))??order.size;
        for(const x of seq(shared.length).sort((a,b)=>rank(a)-rank(b)))
          xmlChild(items,'i',{x,s:selected(shared[x])?1:null});
      }
    }
    slicePart({files,types,rels,xml},kind,doc,c.timeline?++dates:++ordinary,true);
  }
}
function writeExcelSlicers(ctx){
  if(!ctx.s.slicers?.length)return;
  for(const kind of ['slicer','timeline']){
    const doc=newDocument(kind+'s',controlNamespaces[kind].ns),root=doc.documentElement;
    for(const v of ctx.s.slicers){
      const c=sliceCache(v);
      if(!!c.timeline!==(kind==='timeline'))continue;
      const attrs={name:v.name,cache:c.name,caption:v.caption};
      if(c.timeline){
        const start=c.range?.[0]??sliceItems(c).lo;
        Object.assign(attrs,{level:v.level,selectionLevel:v.level,scrollPosition:timelineStamp(start)});
      }else Object.assign(attrs,{rowHeight:241300,columnCount:v.columns>1?v.columns:null});
      xmlChild(root,kind,attrs);
    }
    if(root.childElementCount)slicePart(ctx,kind,doc,ctx.i+1);
  }
}
function writeSlicerDrawing(doc,v,id){
  const anchor=drawNode(doc.documentElement,'xdr:oneCellAnchor'),from=drawNode(anchor,'xdr:from');
  for(const [key,value] of Object.entries({col:v.x,colOff:v.dx*emu,row:v.y,rowOff:v.dy*emu}))
    drawNode(from,'xdr:'+key,{},value);
  drawNode(anchor,'xdr:ext',{cx:v.width*emu,cy:v.height*emu});
  const timeline=sliceCache(v).timeline,uri=controlNamespaces[timeline?'timeline':'slicer'].drawing;
  const alternate=sliceElement(anchor,nsMarkup,'mc:AlternateContent');
  const choice=sliceElement(alternate,nsMarkup,'mc:Choice',{Requires:timeline?'tsle':'a14'});
  choice.setAttributeNS('http://www.w3.org/2000/xmlns/',timeline?'xmlns:tsle':'xmlns:a14',
    timeline?uri:'http://schemas.microsoft.com/office/drawing/2010/main');
  const frame=drawNode(choice,'xdr:graphicFrame',{macro:''}),nv=drawNode(frame,'xdr:nvGraphicFramePr');
  drawNode(nv,'xdr:cNvPr',{id,name:v.name});drawNode(nv,'xdr:cNvGraphicFramePr');
  const xfrm=drawNode(frame,'xdr:xfrm');
  drawNode(xfrm,'a:off',{x:0,y:0});drawNode(xfrm,'a:ext',{cx:0,cy:0});
  const data=drawNode(drawNode(frame,'a:graphic'),'a:graphicData',{uri});
  sliceElement(data,uri,timeline?'tsle:timeslicer':'sle:slicer',{name:v.name});
  const fallback=drawNode(sliceElement(alternate,nsMarkup,'mc:Fallback'),'xdr:sp');
  const prop=drawNode(fallback,'xdr:nvSpPr');
  drawNode(prop,'xdr:cNvPr',{id,name:v.name,descr:v.caption});drawNode(prop,'xdr:cNvSpPr');
  drawNode(drawNode(drawNode(fallback,'xdr:spPr'),'a:prstGeom',{prst:'rect'}),'a:avLst');
  drawNode(anchor,'xdr:clientData');
}
