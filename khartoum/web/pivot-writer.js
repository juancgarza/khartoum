"use strict";
// Build a fresh, local SpreadsheetML pivot cache from the same typed results
// that are saved to sheetData. Never copy a foreign workbook's cache (which
// can retain deleted records, user names and connection details).
function pivotCacheValue(cell,style){
  if(!cell||cell.type===2&&!cell.text)return {type:'m',value:''};
  const value=cell.text;
  if(cell.type===4)return {type:'b',value,v:value==='TRUE'?1:0};
  if(cell.type===16)return {type:'e',value,v:value};
  if(cell.type!==1)return {type:'s',value,v:escapeExcelText(value)};
  if(style&&decimalFormat(style)&&Codec.SSF.is_date(decimalFormat(style))&&+value>=0&&+value<2958466-excelOffset()){
    const absolute=+value+excelOffset();
    const ms=Math.round((absolute+(absolute<60?1:0)-25569)*86400000);
    return {type:'d',value,v:new Date(ms).toISOString().replace(/(?:\.000)?Z$/,'')};
  }
  return {type:'n',value,v:value};
}
function buildPivotCache(source,ordinal,catalog){
  const index=book.sheets.findIndex(s=>s.name===source.sheet);
  const sheet=book.sheets[index];
  if(!sheet)return;
  const table=sheet.tables?.find(t=>t.name===source.table);
  const range=pivotSourceRange(sheet,source),[l,t,r,d]=range;
  if((r-l+1)*(d-t)>1000000||t>=d||table?.header===false)return;
  const columns=[],lookup=new Map(),records=[];
  for(let x=l;x<=r;x++){
    const field=table?.columns[x-l]?.name||model.getCell(index,t+1,x+1)?.text;
    if(!field||lookup.has(field.toUpperCase()))return;
    lookup.set(field.toUpperCase(),columns.length);
    columns.push({field,items:[],ids:new Map(),lookup:new Map()});
  }
  for(let y=t+1;y<=d;y++){
    const row=[];
    for(let x=l;x<=r;x++){
      const key=pivotCacheValue(model.getCell(index,y+1,x+1),sheet.styles[ref(x,y)]);
      row.push(storePivotKey(columns[x-l],key));
    }
    records.push(row);
  }
  const cache={id:ordinal,columns,records,lookup,
    source:table?{name:table.name}:{ref:selectionAddress(range),sheet:sheet.name}};
  buildPivotGroups(cache,source);
  addCacheCalculations(cache,catalog);
  return cache;
}
function storePivotKey(column,key){
  const text=key.value.toUpperCase(),id=key.type+text;
  if(column.ids.has(id))return column.ids.get(id);
  const slot=column.items.length;
  column.items.push(key);
  column.ids.set(id,slot);
  if(!column.lookup.has(text))column.lookup.set(text,slot);
  return slot;
}
function pivotSharedItems(node,column){
  const values=column.items,types=new Set(values.map(item=>item.type));
  const blank=types.delete('m'),dates=types.has('d'),numbers=types.has('n');
  const strings=types.has('s')||types.has('e')||types.has('b');
  const options={count:values.length,containsBlank:blank?1:null,
    containsString:+strings,containsNonDate:+(!dates||types.size>1),
    containsSemiMixedTypes:+(blank||strings||types.size>1),
    containsMixedTypes:types.size>1?1:null,containsDate:dates?1:null,containsNumber:numbers?1:null};
  if(numbers){
    let integer=true,min=Infinity,max=-Infinity;
    for(const item of values)if(item.type==='n'){
      integer&&=Number.isInteger(+item.value);min=Math.min(min,+item.value);max=Math.max(max,+item.value);
    }
    Object.assign(options,{containsInteger:+integer,minValue:min,maxValue:max});
  }
  if(dates){
    const list=values.filter(item=>item.type==='d').map(item=>item.v).sort();
    Object.assign(options,{minDate:list[0],maxDate:list.at(-1)});
  }
  if(values.some(item=>item.value.length>255))options.longText=1;
  const shared=xmlChild(node,'sharedItems',options);
  for(const {type,v} of values)xmlChild(shared,type,{v});
}
function pivotPart(files,types,doc,suffix,id){
  const path='xl/'+(suffix==='Table'?'pivotTables':'pivotCache')+'/pivot'+suffix+id+'.xml';
  contentType(types,path,'spreadsheetml.pivot'+suffix);
  savePart(files,path,doc);
  return path;
}
function setAttributes(node,attrs){
  for(const [key,value] of Object.entries(attrs))if(value!=null)node.setAttribute(key,String(value));
}
function writePivotCaches(state,files,types,wb,rels){
  if(!state.active.size)return;
  const holder=xmlChild(wb.documentElement,'pivotCaches');
  for(const cache of state.active){
    const {id,columns,source,records}=cache;
    const data=newDocument('pivotCacheRecords'),doc=newDocument('pivotCacheDefinition');
    const links=newDocument('Relationships',nsPackage),root=doc.documentElement;
    setAttributes(root,{recordCount:records.length,createdVersion:6,refreshedVersion:6,minRefreshableVersion:3,saveData:1});
    root.setAttributeNS(nsRel,'r:id',addRelationship({rels:links},'pivotCacheRecords','pivotCacheRecords'+id+'.xml'));
    xmlChild(xmlChild(root,'cacheSource',{type:'worksheet'}),'worksheetSource',source);
    const fields=xmlChild(root,'cacheFields',{count:columns.length});
    for(const col of columns){
      const node=xmlChild(fields,'cacheField',{name:escapeExcelText(col.field),databaseField:col.group&&!col.database||col.formula?0:null,
        formula:col.formula?encodeFormula(col.formula):null,numFmtId:col.formula?0:null});
      if((!col.group||col.database)&&!col.formula)pivotSharedItems(node,col.database||col);
      writePivotGroup(node,col);
    }
    data.documentElement.setAttribute('count',records.length);
    for(const row of records){
      const record=xmlChild(data.documentElement,'r');
      for(const index of row)xmlChild(record,'x',{v:index});
    }
    if(cache.slicerId)excel14Child(excelExtension(doc,'{725AE2AE-9491-48BE-B2B4-4EB974FC3084}'),'pivotCacheDefinition',{pivotCacheId:cache.slicerId});
    const path=pivotPart(files,types,doc,'CacheDefinition',id);
    pivotPart(files,types,data,'CacheRecords',id);
    savePart(files,relFile(path),links);
    const rel=addRelationship({rels},'pivotCacheDefinition',path.slice(3));
    xmlChild(holder,'pivotCache',{cacheId:id,'r:id':rel});
  }
}

const pivotSubtotals={SUM:'sum',AVERAGE:'average',COUNT:'count',MIN:'min',MAX:'max',
  PRODUCT:'product',COUNTNUMS:'countNums',STDEV:'stdDev',STDEVP:'stdDevP',STDDEV:'stdDev',STDDEVP:'stdDevP',VAR:'var',VARP:'varP'};
function writeExcelPivots(ctx,state){
  const {files,types,i}=ctx;
  for(const view of model.pivots?.[i]||[]){
    state.catalogs??=pivotCatalogs();
    const key=state.catalogs.get(view);
    if(!state.caches.has(key))state.caches.set(key,buildPivotCache(view.source,state.caches.size+1,key));
    const cache=state.caches.get(key);
    if(!cache||!writePivotTable(ctx,state,cache,view))state.skipped++;
  }
}
function writePivotTable(ctx,state,cache,view){
  const {files,types}=ctx;
  const {rows,cols,rowFields,colFields,pages,values,first,range}=view;
  const pageFields=view.pageFields||pages.map(p=>p.field);
  const index=name=>cache.lookup.get(name.toUpperCase());
  const rowIds=rowFields.map(index),colIds=colFields.map(index),pageIds=pageFields.map(index);
  const dimensions=[...rowIds,...colIds,...pageIds];
  if(dimensions.includes(undefined)||new Set(dimensions).size!==dimensions.length||
    values.some(m=>!cache.lookup.has(m.field.toUpperCase())||!Object.hasOwn(pivotSubtotals,m.aggregate)))return false;
  const multiple=values.length>1,byRow=multiple&&rows.some(row=>row.measure>0);
  const ordered=new Map(dimensions.map(id=>[id,new Map()]));
  // A PivotTable's field order can differ from the order in the cache.
  function itemId(item){
    const id=index(item.field),column=cache.columns[id],order=ordered.get(id);
    const value=item.value,raw=value.toUpperCase();
    const shared=column.group&&Number.isSafeInteger(item.groupId)&&column.items[item.groupId+1]?item.groupId+1:
      column.ids.get((item.numeric?item.date?'d':'n':'s')+raw)??column.lookup.get(raw)??
      storePivotKey(column,!value?{type:'m',value:''}:item.numeric?{type:'n',value,v:value}:{type:'s',value,v:escapeExcelText(value)});
    if(!order.has(shared))order.set(shared,order.size);
    return order.get(shared);
  }
  for(const axis of [rows,cols])for(const line of axis)for(const item of line.items){
    if(!ordered.has(index(item.field)))return false;
    itemId(item);
  }
  for(const item of pages){
    if(!pageIds.includes(index(item.field)))return false;
    itemId(item);
  }
  const doc=newDocument('pivotTableDefinition'),root=doc.documentElement;
  const number=++state.count;
  let name=view.name;
  if(state.names.has(name.toUpperCase()))name='PivotTable'+number;
  while(state.names.has(name.toUpperCase()))name+='_';
  state.names.add(name.toUpperCase());
  const grand=axis=>axis.some(line=>line.measure!==-1&&!line.items.length);
  const compact=view.reportLayout?view.reportLayout==='compact':first[0]-range[0]<rowFields.length;
  const outline=compact||view.reportLayout==='outline';
  const report=pivotReportOptions(view);
  setAttributes(root,{name,cacheId:cache.id,dataCaption:'Values',createdVersion:6,updatedVersion:6,
    minRefreshableVersion:3,dataOnRows:byRow?1:null,applyNumberFormats:0,applyWidthHeightFormats:1,
    showError:view.errorCaption!=null?1:null,errorCaption:view.errorCaption?escapeExcelText(view.errorCaption):null,
    showMissing:view.missingCaption?1:null,missingCaption:view.missingCaption?escapeExcelText(view.missingCaption):null,
    rowGrandTotals:+grand(cols),colGrandTotals:+grand(rows),useAutoFormatting:1,indent:report.indent,
    rowHeaderCaption:compact||report.rowCaption!=='Row Labels'?escapeExcelText(report.rowCaption):null,
    grandTotalCaption:report.grandCaption==='Grand total'?null:escapeExcelText(report.grandCaption),
    compact:+compact,compactData:+compact,outline:+outline,outlineData:+outline});
  xmlChild(root,'location',{ref:selectionAddress(range),firstHeaderRow:Math.min(1,first[1]-range[1]),
    firstDataRow:first[1]-range[1],firstDataCol:first[0]-range[0],
    rowPageCount:pageIds.length||null,colPageCount:pageIds.length?1:null});
  const filters=slicePivotFields(ctx.s,view,cache);
  for(const f of view.fieldFilters||[]){
    const id=index(f.field);
    if(id==null||cache.columns[id].formula)throw Error('Check the filter on '+f.field+' before exporting.');
    if(!f.items)continue;
    if(!filters.has(id))filters.set(id,[]);
    filters.get(id).push(slicePredicate(f));
  }
  const folded=new Map();
  for(const item of view.collapsed||[]){
    const id=index(item.field);
    if(!folded.has(id))folded.set(id,new Set());
    folded.get(id).add(pivotMemberKey(item));
  }
  const pivotFields=xmlChild(root,'pivotFields',{count:cache.columns.length});
  for(const [id,field] of cache.columns.entries()){
    const axis=rowIds.includes(id)?'axisRow':colIds.includes(id)?'axisCol':pageIds.includes(id)?'axisPage':null;
    const axisItems=axis==='axisRow'?rows:cols,ids=axis==='axisRow'?rowIds:colIds;
    const level=ids.indexOf(id)+1;
    const subtotal=level>0&&level<ids.length&&(view.subtotals??axisItems.some(entry=>entry.items.length===level));
    const top=subtotal&&axis==='axisRow'&&view.subtotalTop;
    const sort=view.sorts?.find(s=>index(s.field)===id);
    const node=xmlChild(pivotFields,'pivotField',{axis,showAll:0,defaultSubtotal:field.formula?0:axis?+subtotal:null,
      measureFilter:view.fieldFilters?.some(f=>!f.items&&!f.type.startsWith('caption')&&index(f.field)===id)?1:null,
      dragToRow:field.formula?0:null,dragToCol:field.formula?0:null,dragToPage:field.formula?0:null,
      sortType:sort?.order,subtotalTop:subtotal?Number(!!top):null,compact:axis?Number(axis==='axisRow'&&compact):null,
      outline:axis?Number(axis==='axisRow'&&(outline||!!top)):null,
      insertBlankRow:axis==='axisRow'&&level===1&&report.blankRows?1:null,
      dataField:values.some(v=>index(v.field)===id)?1:null});
    const filter=filters.get(id);
    if(!axis&&!filter)continue;
    const order=ordered.get(id)||new Map();
    for(const j of field.items.keys())if(!order.has(j))order.set(j,order.size);
    const items=xmlChild(node,'items',{count:order.size+Number(subtotal)});
    for(const x of order.keys())xmlChild(items,'item',{x,h:filter?.some(test=>!test(field.items[x]))?1:null,
      sd:folded.get(id)?.has(pivotMemberKey(field.items[x]))?0:null});
    if(subtotal)xmlChild(items,'item',{t:'default'});
    if(sort?.measure!=null){
      const area=xmlChild(xmlChild(node,'autoSortScope'),'pivotArea',{dataOnly:0,outline:0,fieldPosition:level-1});
      const ref=xmlChild(xmlChild(area,'references',{count:1}),'reference',{field:4294967294,count:1,selected:0});
      xmlChild(ref,'x',{v:sort.measure});
    }
    if(axis==='axisRow'&&!outline&&report.repeatFields.includes(field.field)){
      const ext=xmlChild(xmlChild(node,'extLst'),'ext',{uri:'{2946ED86-A175-432a-8AC1-64E0C546D7DE}'});
      excel14Child(ext,'pivotField',{fillDownLabels:1});
    }
  }
  function writeAxis(tag,fields,entries,useValues){
    const ids=fields.slice(),position=view.measurePosition??fields.length;
    if(useValues)ids.splice(position,0,-2);
    if(ids.length){
      const group=xmlChild(root,tag+'Fields',{count:ids.length});
      for(const x of ids)xmlChild(group,'field',{x});
    }
    const list=xmlChild(root,tag+'Items',{count:entries.length});
    let previous=[];
    for(const entry of entries){
      const m=Math.max((entry.headerMeasure||entry.measure||1)-1,0);
      const groupLine=tag==='row'&&outline&&!entry.bottom&&(entry.header||!useValues||position<=entry.items.length);
      const type=entry.measure===-1&&!entry.header?'blank':fields.length&&!entry.items.length&&!entry.header?'grand':
        entry.items.length<fields.length&&!groupLine?'default':undefined;
      const keys=entry.items.map(itemId);
      if(useValues&&position<=keys.length&&(!entry.header||entry.headerMeasure))keys.splice(position,0,m);
      if(type&&!keys.length)keys.push(0);
      let repeat=0;
      if(!type)while(repeat<keys.length-1&&keys[repeat]===previous[repeat])repeat++;
      const node=xmlChild(list,'i',{t:type,r:repeat||null,i:m||null});
      for(const v of keys.slice(repeat))xmlChild(node,'x',{v});
      previous=type?[]:keys;
    }
  }
  if(!view.filterOnly){
    writeAxis('row',rowIds,rows,byRow);
    writeAxis('col',colIds,cols,multiple&&!byRow);
  }
  if(pageIds.length){
    const filters=xmlChild(root,'pageFields',{count:pageIds.length});
    for(const fld of pageIds){
      const selection=pages.find(item=>index(item.field)===fld);
      xmlChild(filters,'pageField',{fld,item:selection?itemId(selection):null,hier:-1});
    }
  }
  const measures=values.length?xmlChild(root,'dataFields',{count:values.length}):null;
  for(const m of values){
    const fmt=m.format||pivotNumberFormat(m.show,!m.aggregate.startsWith('COUNT')&&cache.columns[index(m.field)].format);
    const baseField=m.baseField?index(m.baseField):0,extended=pivotExtensions.has(m.show);
    let baseItem=0;
    if(pivotNeedsItem(m.show)){
      if(!ordered.has(baseField))throw Error('Choose a base field on the rows or columns of '+view.name+'.');
      if(!m.baseItem||m.baseItem==='previous')baseItem=1048828;
      else if(m.baseItem==='next')baseItem=1048829;
      else baseItem=itemId({...m.baseItem,field:m.baseField});
    }
    const node=xmlChild(measures,'dataField',{name:escapeExcelText(m.caption),fld:index(m.field),
      numFmtId:fmt?ctx.styles.numberFormat(fmt):null,subtotal:pivotSubtotals[m.aggregate],
      showDataAs:!extended&&pivotAs.some(([k])=>k===m.show)?m.show:null,baseField,baseItem});
    if(extended){
      const ext=xmlChild(xmlChild(node,'extLst'),'ext',{uri:'{E15A36E0-9728-4e99-A89B-3F7291B0FE68}'});
      excel14Child(ext,'dataField',{pivotShowAs:m.show});
    }
  }
  xmlChild(root,'pivotTableStyleInfo',{name:'PivotStyleLight16',showRowHeaders:1,showColHeaders:1,
    showRowStripes:0,showColStripes:0,showLastColumn:1});
  writePivotFilters(root,view,index);
  const path=pivotPart(files,types,doc,'Table',number);
  const links=newDocument('Relationships',nsPackage);
  addRelationship({rels:links},'pivotCacheDefinition','../pivotCache/pivotCacheDefinition'+cache.id+'.xml');
  savePart(files,relFile(path),links);
  addRelationship(ctx,'pivotTable','../'+path.slice(3));
  state.reportNames.set(view,name);
  state.active.add(cache);
  return true;
}
