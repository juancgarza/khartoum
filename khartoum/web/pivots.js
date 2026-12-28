"use strict";
// An axis is as long as the visible row/column labels. This stays compact
// even for a large two-dimensional table. Never ship cached query results.
const pivotAggregates={SUM:'Sum',AVERAGE:'Average',COUNT:'Count',MIN:'Min',MAX:'Max',PRODUCT:'Product',COUNTNUMS:'Count Numbers',
  STDEV:'StdDev',STDEVP:'StdDevp',VAR:'Var',VARP:'Varp'};
function pivotValue(field,aggregate,caption){
  return {field,aggregate,caption:caption||pivotAggregates[aggregate]+' of '+field};
}
function pivotSourceRange(source,spec){
  const t=source.tables?.find(t=>t.name===spec.table);
  if(!t)return spec.range.slice();
  return [t.range[0],t.range[1],t.range[2],tableBody(t)[3]];
}
function pivotReport(s){
  const spec=s.pivot,base=book.sheets.find(tab=>tab.name===spec.sheet);
  if(!base||!spec.width||!spec.height)return;
  const range=pivotSourceRange(base,spec),[l,t]=range;
  const table=base.tables?.find(tab=>tab.name===spec.table);
  const heading=x=>table?.columns[x-l]?.name||base.rows[t]?.[x]?.replace(/^'/,'')||col(x);
  const [x,y]=spec.at||[0,0],{width,height,totals}=spec;
  const first=[x+1,y+1],right=x+width-1,bottom=y+height-1;
  const row=heading(spec.row),column=spec.column>=0?heading(spec.column):null;
  function entry(field,x,y){
    const input=s.rows[y]?.[x]||'',label=input.replace(/^'/,'');
    const value=label==='(blank)'?'':label;
    return {items:[{field,value,label,numeric:numeric(input)}]};
  }
  const rows=seq(height-1).map(j=>totals&&j===height-2?{items:[]}:entry(row,x,first[1]+j));
  const cols=seq(width-1).map(j=>!column||totals&&j===width-2?{items:[]}:entry(column,first[0]+j,y));
  const values=[pivotValue(heading(spec.measure),spec.aggregate)];
  const pages=spec.filter>=0?[{field:heading(spec.filter),value:spec.match}]:[];
  return {range:[x,y,right,bottom],first,rows,cols,pages,values,name:spec.name||'PivotTable',
    source:{sheet:base.name,range,table:table?.name},rowFields:[row],colFields:column?[column]:[],live:true};
}
function sheetPivots(s){
  const list=s.pivotViews||[];
  const report=s.pivot&&pivotReport(s);
  return report?[...list,report]:list;
}
function pivotAt(x=a.x,y=a.y,index=book.index){
  return model.pivots?.[index]?.find(view=>inRect(x,y,view.range)||view.filterOnly&&inRect(x,y,pivotPageArea(view)));
}
function pivotRecords(lines,index,view){
  if(view.filterOnly)return;
  const [l,t,r,d]=view.range;
  const id=(x,y)=>index*tabStride+cellKey(y+1,x+1);
  const field=v=>packField(v).replaceAll('\t','\x01t');
  lines.push(['V'+id(l,t),id(r,d),id(...view.first),
    ...view.values.flatMap(v=>[field(v.caption),field(v.field)])].join('\t'));
  const send=(tag,{measure,items})=>lines.push([tag,measure===-1?'-':measure||0,
    ...items.flatMap(item=>[field(item.field),field(item.value),field(item.label??item.value)])].join('\t'));
  for(const row of view.rows)send('VR',row);
  for(const column of view.cols)send('VC',column);
  if(view.pages.length)send('VP',{items:view.pages});
}
function pivotIntersection(view,x,y){
  const row=view?.rows[y-view.first[1]],col=view?.cols[x-view.first[0]];
  if(!row||!col||row.measure===-1||col.measure===-1)return;
  const measure=view.values[(row.measure||col.measure||1)-1];
  return {measure,items:row.items.concat(col.items)};
}
function pickedPivotReference(first,last,prefix,input,force=false){
  if(first!==last||!force&&book.pivotReferences===false||!/(?:^=|[+\-*/^&])\s*$/.test(input))return;
  const [x,y]=position(first),view=pivotAt(x,y),hit=pivotIntersection(view,x,y);
  if(!hit)return;
  const {measure,items}=hit;
  const caption=view.values.filter(v=>v.field===measure.field).length>1?measure.caption:measure.field;
  const args=[excelString(caption),prefix+absolute(view.range[0],view.range[1])];
  for(const item of items)args.push(excelString(item.field),
    item.numeric&&numeric(item.value)?item.value:excelString(item.label??item.value));
  return 'GETPIVOTDATA('+args.join(',')+')';
}

function validatePivotView(v){
  const check=ok=>{if(!ok)throw Error('Invalid PivotTable metadata.')};
  checkPivotGroups(v?.groups);
  checkPivotCalculations(v?.calculated);
  const text=t=>typeof t==='string'&&t.length<=65534;
  const name=t=>text(t)&&t.length>0;
  const list=(a,n)=>Array.isArray(a)&&a.length<=n;
  const rect=a=>{check(list(a,4)&&a.length===4);safeArea(...a,Number.MAX_SAFE_INTEGER)};
  check(name(v?.name)&&!v.live&&name(v.source?.sheet));
  rect(v.source.range);rect(v.range);
  check(v.source.table==null||name(v.source.table));
  check(list(v.first,2)&&v.first.length===2&&v.first.every(Number.isInteger)&&inRect(...v.first,v.range));
  check(list(v.values,256)&&(v.values.length||v.filterOnly)&&v.values.every(m=>name(m?.field)&&name(m.caption)&&name(m.aggregate)));
  if(v.errorCaption!=null)check(text(v.errorCaption));
  if(v.missingCaption!=null)check(text(v.missingCaption));
  for(const m of v.values){
    if(m.format!=null)check(name(m.format)&&m.format.length<=512);
    if(m.baseField!=null)check(name(m.baseField));
    if(m.baseItem!=null)check(['previous','next'].includes(m.baseItem)||text(m.baseItem?.value));
  }
  if(v.measurePosition!=null)check(Number.isInteger(v.measurePosition)&&v.measurePosition>=0&&v.measurePosition<=126);
  checkPivotFilters(v.fieldFilters,v.values);
  for(const fields of [v.rowFields,v.colFields,v.pageFields])check(list(fields,126)&&fields.every(name));
  const valid=items=>list(items,126)&&items.every(o=>name(o?.field)&&text(o.value)&&
    (o.label==null||text(o.label))&&(!o.numeric||numeric(o.value)));
  check(valid(v.pages));
  validatePivotLayout(v);
  if(v.filterOnly){
    check(!v.values.length&&v.pageFields.length&&!v.rowFields.length&&!v.colFields.length&&list(v.rows,0)&&list(v.cols,0));
    safeArea(...pivotPageArea(v));return;
  }
  for(const [entries,n] of [[v.rows,v.range[3]-v.first[1]+1],[v.cols,v.range[2]-v.first[0]+1]]){
    check(list(entries,blockLimit)&&entries.length===n);
    for(const entry of entries)check(valid(entry?.items)&&
      (entry.header==null||entry.header===true&&entry.measure===-1&&(entry.items.length>0||entry.headerMeasure>0))&&
      (entry.headerMeasure==null||entry.header&&Number.isInteger(entry.headerMeasure)&&entry.headerMeasure>0&&entry.headerMeasure<=v.values.length)&&
      (entry.bottom==null||typeof entry.bottom==='boolean')&&(entry.measure==null||
      Number.isInteger(entry.measure)&&entry.measure>=-1&&entry.measure<=v.values.length));
  }
}
function validatePivotMetadata(s){
  if(s.pivotViews!=null){
    if(!Array.isArray(s.pivotViews)||s.pivotViews.length>1024)throw Error('Invalid PivotTable list.');
    for(const view of s.pivotViews)validatePivotView(view);
  }
  if(s.pivot){
    const {row,column,filter,measure,range:[l,,r],sheet,match,aggregate,width,height}=s.pivot;
    const valid=x=>Number.isInteger(x)&&x>=l&&x<=r;
    if(typeof sheet!=='string'||!valid(row)||!valid(measure)||column!==-1&&!valid(column)||
      filter!==-1&&(!valid(filter)||typeof match!=='string')||!Object.hasOwn(pivotAggregates,aggregate)||
      width<2||height<2)throw Error('Invalid pivot fields.');
    const [x,y]=s.pivot.at||[0,0];safeArea(x,y,x+width-1,y+height-1);
  }
}

function movePivotViews(s,horizontal,index,last,remove,shiftedRange,span){
  const pos=horizontal?0:1;
  const update=(range,caption)=>{
    const next=shiftedRange(range);
    if(!next)throw Error('Convert the '+caption+' to cells before deleting it.');
    return next;
  };
  for(const p of sheetPivots(s)){
    // An insertion at the leading edge moves the entire report. A partial
    // change would detach the visible labels from their data coordinates.
    const block=p.filterOnly?[...pivotPageArea(p).slice(0,3),p.range[3]]:p.range;
    if(span&&!span.touches(block))continue;
    if(remove?index<=block[pos+2]&&last>block[pos]:index>block[pos]&&index<=block[pos+2])
      throw Error('Move the selection outside the PivotTable or convert it to cells first.');
    const bounds=update(p.range,'pivot');
    if(p.live)s.pivot.at=bounds.slice(0,2);
    else{
      p.first[pos]+=bounds[pos]-p.range[pos];
      p.range=bounds;
    }
  }
  for(const tab of book.sheets)for(const view of tab.pivotViews||[]){
    if(view.source.sheet===s.name)view.source.range=update(view.source.range,'pivot source');
  }
}
function convertPivot(view){
  const p=panel('Convert pivot to cells','Convert',()=>{
    change(()=>{
      const s=current();
      for(const tab of book.sheets)for(const p of tab.plots||[])
        if(chartSource(tab,p)===s&&p.pivot===view.name)delete p.pivot;
      if(view.live)delete s.pivot;
      else s.pivotViews=s.pivotViews.filter(v=>v!==view);
    });
  });
  p.content.append(element('p','',view.name+' will become a regular range. Its cells and formulas will remain. GETPIVOTDATA formulas that use this report will return #REF!.'));
  p.open();
}
function renamePivotField(view,previous,next){
  const rename=v=>v.toUpperCase()===previous.toUpperCase()?next:v;
  for(const g of view.groups||[])g.field=rename(g.field);
  for(const f of view.calculated||[]){
    f.formula=renamePivotOperand(f.formula,previous,next);
  }
  if(view.repeatFields)view.repeatFields=view.repeatFields.map(rename);
  for(const key of ['rowFields','colFields','pageFields'])view[key]=view[key].map(rename);
  for(const entry of [...view.rows,...view.cols])for(const item of entry.items)item.field=rename(item.field);
  for(const item of view.pages)item.field=rename(item.field);
  for(const list of [view.fieldFilters,view.collapsed,view.sorts])for(const item of list||[])item.field=rename(item.field);
  for(const measure of view.values){
    measure.field=rename(measure.field);
    if(measure.baseField)measure.baseField=rename(measure.baseField);
  }
}
