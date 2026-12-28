"use strict";
// Resolve the two levels of indirection in an Excel PivotTable: an axis
// entry selects an item in the pivot field, which selects a shared item in
// the cache field. No external connection or binary record is ever loaded.
// A report may still name the source heading as it was before a unit
// or other parenthetical qualifier changed. Match one literal heading
// only when every other physical column agrees, in order. Always keep
// the visible measure captions. A moved field must match by name.
function reconcilePivotHeading(next,source,fields,nodes,warnings){
  const tab=next.sheets.find(s=>s.name===source.sheet),[l,y,r]=source.range;
  const physical=fields.filter((f,i)=>!nodes[i].hasAttribute('databaseField')||flag(nodes[i],'databaseField'));
  if(!tab||physical.length!==r-l+1||physical.length<2||fields.some(f=>f.formula))return;
  const table=tab.tables?.find(t=>t.name===source.table);
  const changed=[],seen=new Set();
  for(const [i,col] of physical.entries()){
    const raw=table?.columns[i]?.name||tab.rows[y]?.[l+i];
    if(!raw||!table&&/^[=+@]/.test(raw))return;
    const name=table?raw:raw.replace(/^'/,'');
    if(!validColumnName(name)||seen.has(name.toUpperCase()))return;
    seen.add(name.toUpperCase());
    if(col.field.toUpperCase()!==name.toUpperCase())changed.push({col,name});
    if(changed.length>1)return;
  }
  if(changed.length!==1)return;
  const {col,name}=changed[0],before=col.field;
  if(seen.has(before.toUpperCase())||fields.some(f=>f.field.toUpperCase()===name.toUpperCase()))return;
  const stem=s=>s.trim().replace(/\s+\([^()]+\)$/u,'').trim().toUpperCase();
  if(!stem(name)||stem(name)!==stem(before))return;
  col.field=name;
  warnings?.add('A PivotTable field was matched to its worksheet heading after a change in spacing or parentheses.');
  return {before,name};
}
function excelPivotCache(files,path,next,warnings){
  const root=xmlPart(files,path).documentElement,cs=child(root,'cacheSource');
  const ws=child(cs,'worksheetSource');
  if(attr(cs,'type')!=='worksheet'||!ws||relAttr(ws))return;
  let source;
  if(attr(ws,'name')){
    const target=tableByName(attr(ws,'name'),next);
    if(!target)return;
    const {table,i}=target;
    source={sheet:next.sheets[i].name,table:table.name,range:[...table.range.slice(0,3),tableBody(table)[3]]};
  }else if(attr(ws,'ref')){
    const sheet=next.sheets.find(s=>s.name.toUpperCase()===attr(ws,'sheet').toUpperCase());
    if(sheet)source={sheet:sheet.name,range:rangeOf(attr(ws,'ref'))};
  }
  if(!source)return;
  const nodes=childrenNamed(child(root,'cacheFields'),'cacheField');
  const fields=nodes.map(n=>({
    field:readExcelString(attr(n,'name')),shared:child(n,'sharedItems'),group:child(n,'fieldGroup'),
    formula:n.hasAttribute('formula')?decodeFormula(attr(n,'formula')).replace(/^=/,''):''
  }));
  if(fields.length>maxCols||!fields.length)return;
  const slicerId=attr(firstTag(child(root,'extLst'),'pivotCacheDefinition'),'pivotCacheId');
  const heading=reconcilePivotHeading(next,source,fields,nodes,warnings);
  const calculated=readCacheCalculations(fields);
  return {fields,source,heading,groups:readPivotGroups(fields,!!next.date1904),date1904:!!next.date1904,calculated,slicerId};
}
function excelPivotKey(node,date1904=false){
  const type=node?.localName,v=readExcelString(attr(node,'v'));
  if(type==='s'||type==='e')return {value:v};
  if(type==='d'){
    const day=excelDate(v.slice(0,10),date1904);
    const rest=v.length>10?Date.parse('1970-01-01T'+v.slice(11).replace(/Z?$/,'Z'))/86400000:0;
    if(Number.isFinite(day+rest))return {value:String(day+rest),numeric:true,date:true};
  }
  if(type==='b')return {value:['1','true'].includes(v)?'TRUE':'FALSE',logical:true};
  if(type==='n'&&numeric(v))return {value:String(+v),numeric:true};
  if(type==='m')return {value:'',label:'(blank)'};
  throw Error('Unsupported PivotTable cache item.');
}
function readPivotView(xml,cache,s,numberFormats){
  const root=xml.documentElement,loc=child(root,'location');
  if(!loc)return;
  const filterOnly=!child(root,'dataFields')&&!!child(root,'pageFields')&&!child(root,'rowFields')&&!child(root,'colFields');
  const range=rangeOf(attr(loc,'ref')),[l,t,r,d]=range;
  const first=[l+Number(attr(loc,'firstDataCol')),t+Number(attr(loc,'firstDataRow'))];
  const [left,top]=first;
  if(!first.every(Number.isInteger)||!inRect(left,top,range))return;
  const fields=childrenNamed(child(root,'pivotFields'),'pivotField');
  const name=index=>cache.fields[index]?.field;
  const measureNodes=childrenNamed(child(root,'dataFields'),'dataField');
  const values=measureNodes.map(node=>{
    const aggregate=(attr(node,'subtotal')||'sum').toUpperCase().replace(/^STDDEV/,'STDEV');
    const extra=node.getElementsByTagNameNS(nsExcel14,'dataField')[0];
    const show=attr(extra,'pivotShowAs')||attr(node,'showDataAs')||'normal';
    const id=+attr(node,'numFmtId'),format=id&&(numberFormats?.get(id)||Codec.SSF._table[id]);
    const value={...pivotValue(name(+attr(node,'fld')),aggregate,readExcelString(attr(node,'name'))),show};
    if(format&&format.length<=512)value.format=format;
    return value;
  });
  if(!values.length&&!filterOnly||values.length>256||values.some(v=>!v.field))return;
  const member=(index,id,x,y)=>{
    const field=cache.fields[index],item=child(fields[index],'items')?.children[id];
    if(!item?.hasAttribute('x')||!field?.field)throw Error('Unknown pivot field.');
    const source=child(field.group,'groupItems')||field.shared;
    const key=excelPivotKey(source?.children[+attr(item,'x')],cache.date1904);
    const style=s.styles[ref(x,y)]||{};
    const label=readExcelString(attr(item,'n'))||key.label||
      (key.numeric?renderedValue(key.value,+key.value,style,cache.date1904):key.value);
    return {field:field.field,...key,label,...(cache.groups.some(g=>g.name===field.field)?{groupId:+attr(item,'x')-1}:{})};
  };
  for(const [j,v] of values.entries()){
    if(!pivotNeedsBase(v.show))continue;
    const node=measureNodes[j],id=+attr(node,'baseField'),choice=+attr(node,'baseItem');
    v.baseField=name(id);
    if(pivotNeedsItem(v.show)){
      if(choice===1048828||choice===1048829)v.baseItem=choice===1048829?'next':'previous';
      else v.baseItem=member(id,choice,l,t);
    }
  }
  const readAxis=(tag,n)=>{
    const axis=childrenNamed(child(root,tag+'Fields'),'field').map(node=>+attr(node,'x'));
    const entries=childrenNamed(child(root,tag+'Items'),'i');
    const names=axis.filter(id=>id!==-2).map(name);
    if(n>blockLimit||entries.length>blockLimit||axis.length>126||names.some(v=>!v))throw Error('Unsupported pivot dimensions.');
    if(!entries.length&&!axis.length&&n===1)return {list:[{items:[]}],names};
    if(entries.length!==n)throw Error('Pivot labels do not match the stored range.');
    const valuesKey=[];
    let previous=[];
    const list=entries.map((entry,i)=>{
      const type=attr(entry,'t')||'data';
      const measure=axis.includes(-2)?Number(attr(entry,'i'))+1:0;
      if(type==='grand')return {items:[],measure};
      if(type==='blank')return {items:[],measure:-1};
      const repeat=+attr(entry,'r');
      if(!Number.isInteger(repeat)||repeat<0||repeat>previous.length)throw Error('Invalid pivot repeat.');
      const keys=previous.slice(0,repeat).concat(childrenNamed(entry,'x').map(x=>+attr(x,'v')));
      previous=keys;
      valuesKey[i]=axis.indexOf(-2)>=0&&keys.length>axis.indexOf(-2);
      const items=[];
      for(let j=0;j<Math.min(axis.length,keys.length);j++){
        if(axis[j]===-2)continue;
        const x=tag==='row'?Math.min(l+j,left-1):left+i;
        const y=tag==='row'?top+i:Math.max(t,top-axis.length+j);
        items.push(member(axis[j],keys[j],Math.max(l,x),y));
      }
      return {items,measure};
    });
    return {list,names,position:axis.indexOf(-2),axis,entries,valuesKey};
  };
  const unused={list:[],names:[]};
  const row=filterOnly?unused:readAxis('row',d-top+1),col=filterOnly?unused:readAxis('col',r-left+1);
  const measurePosition=Math.max(row.position??-1,col.position??-1);
  const sorts=[],collapsed=[];
  const managed=row.list.slice(0,16).some((_,i)=>s.rows[top+i]?.[left]?.startsWith('='));
  const report=readReportOptions(root,fields,row.axis||[],first,range,row.names,managed);
  let subtotalTop=false,subtotals=false;
  for(const [id,node] of fields.entries()){
    const field=name(id);
    if(!row.names.includes(field)&&!col.names.includes(field))continue;
    const order=attr(node,'sortType'),scope=child(node,'autoSortScope');
    if(order==='ascending'||order==='descending'){
      if(!scope)sorts.push({field,order});
      else{
        const refs=descendants(scope,'reference');
        const m=+attr(child(refs[0],'x'),'v');
        if(refs.length===1&&attr(refs[0],'field')==='4294967294'&&values[m])sorts.push({field,order,measure:m});
      }
    }
    const outer=row.names.slice(0,-1).includes(field)||col.names.slice(0,-1).includes(field);
    if(!outer)continue;
    if(!node.hasAttribute('defaultSubtotal')||flag(node,'defaultSubtotal')){
      subtotals=true;
      if(row.names.includes(field)&&(flag(node,'subtotalTop')||!node.hasAttribute('subtotalTop')&&
        (flag(node,'outline')||pivotGrouped(report))))subtotalTop=true;
    }
    for(const [j,item] of childrenNamed(child(node,'items'),'item').entries()){
      if(!item.hasAttribute('x')||!item.hasAttribute('sd')||flag(item,'sd'))continue;
      collapsed.push({field,value:member(id,j,l,t).value});
    }
  }
  if(pivotGrouped(report)){
    // A compact or outline parent can have a label but no numerical row.
    // Preserve that distinction for GETPIVOTDATA, drill-down and refresh.
    const folded=new Set(collapsed.map(pivotFoldKey));
    for(const [i,entry] of row.list.entries()){
      const depth=entry.items.length,next=row.list[i+1];
      const type=attr(row.entries[i],'t');
      if(type==='blank'||type==='grand')continue;
      // A one-measure report may omit the final Values key on a
      // complete detail row. No extra level is needed to pick its measure.
      const single=values.length===1&&row.position===row.names.length&&depth===row.names.length;
      if(row.position>=0&&type!=='default'&&!row.valuesKey[i]&&depth&&!single){
        entry.measure=-1;entry.header=true;continue;
      }
      if(!depth&&row.valuesKey[i]&&row.position===0&&row.names.length){
        entry.headerMeasure=entry.measure;entry.measure=-1;entry.header=true;continue;
      }
      if(!depth||depth>=row.names.length)continue;
      if(type==='default'){
        if(!subtotalTop&&!folded.has(pivotFoldKey(entry.items.at(-1))))entry.bottom=true;
        continue;
      }
      const field=fields[row.axis.filter(x=>x>=0)[depth-1]];
      const heading=attr(field,'defaultSubtotal')==='0'||attr(field,'subtotalTop')==='0'||!subtotalTop;
      if(heading&&next?.items.length>depth&&pivotSameParent(entry,next,depth-1,null)){
        if(entry.measure>0&&row.valuesKey[i])entry.headerMeasure=entry.measure;
        entry.measure=-1;entry.header=true;
      }
    }
  }
  const pages=[],pageFields=[];
  for(const filter of childrenNamed(child(root,'pageFields'),'pageField')){
    const index=+attr(filter,'fld');
    pageFields.push(name(index));
    if(filter.hasAttribute('item'))pages.push(member(index,+attr(filter,'item'),l,Math.max(0,t-2)));
  }
  const fieldFilters=readPivotFilters(root,fields,cache);
  const active=new Set([...row.names,...col.names,...pageFields,...fieldFilters.map(f=>f.field)]);
  const groups=cache.groups.filter(g=>active.has(g.name));
  const calculated=structuredClone(cache.calculated);
  for(const item of calculated){
    const j=values.findIndex(v=>v.field===item.name&&v.show==='normal');
    if(j<0)continue;
    const tr=row.list.findIndex(r=>r.measure===j+1),tc=col.list.findIndex(c=>c.measure===j+1);
    const style=s.styles[ref(left+Math.max(0,tc),top+Math.max(0,tr))];
    if(style&&decimalFormat(style))item.format=decimalFormat(style);
  }
  return {name:attr(root,'name')||'PivotTable',range,first,values,pages,pageFields,...(groups.length?{groups}:{}),
    rowFields:row.names,colFields:col.names,rows:row.list,cols:col.list,source:structuredClone(cache.source),
    ...(calculated.length?{calculated}:{}),...(fieldFilters.length?{fieldFilters}:{}),
    ...(measurePosition>=0?{measurePosition}:{}),...(sorts.length?{sorts}:{}),
    ...report,...(subtotalTop?{subtotalTop}:{}),...(collapsed.length?{collapsed}:{}),
    ...(row.names.length>1||col.names.length>1?{subtotals}:{}),
    ...(flag(root,'showError')?{errorCaption:readExcelString(attr(root,'errorCaption'))}:{}),
    ...(attr(root,'missingCaption')&&attr(root,'showMissing')!=='0'?{missingCaption:readExcelString(attr(root,'missingCaption'))}:{}),
    ...(filterOnly?{filterOnly:true}:{}),managed};
}
function readExcelPivots(files,next,meta,wb,rels,warnings,numberFormats){
  const caches=new Map(),sources=new Map();
  for(const n of childrenNamed(child(wb.documentElement,'pivotCaches'),'pivotCache')){
    const rel=rels.get(relAttr(n));
    if(rel?.type==='pivotCacheDefinition'&&!rel.external)sources.set(attr(n,'cacheId'),rel.target);
  }
  const processed=new Set();
  for(const [i,tab] of meta.entries())for(const rel of tab.rels.values()){
    if(rel.type!=='pivotTable')continue;
    if(rel.external||processed.has(rel.target)||processed.size>=1024){warnings.add('unavailable pivot reports');continue}
    processed.add(rel.target);
    const s=next.sheets[i];
    try{
      const xml=xmlPart(files,rel.target),root=xml.documentElement;
      const path=sources.get(attr(root,'cacheId'));
      if(!path||!files[path])throw Error('Unavailable pivot source.');
      if(!caches.has(path))caches.set(path,excelPivotCache(files,path,next,warnings));
      const cache=caches.get(path);
      const view=cache&&readPivotView(xml,cache,s,numberFormats);
      if(!view)throw Error('Unsupported pivot layout.');
      validatePivotView(view);
      if(s.pivotViews?.some(v=>overlap(v.range,view.range)))throw Error('Overlapping pivot reports.');
      (s.pivotViews??=[]).push(view);
    }catch{warnings.add('some pivot reports')}
  }
  return Array.from(caches.values()).filter(Boolean);
}
