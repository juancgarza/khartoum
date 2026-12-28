"use strict";
// The editor builds the visible row and column hierarchy. Each intersection
// remains a normal formula evaluated in Blood, including totals and filters.
const pivotCalcs=[['SUM','Sum'],['COUNT','Count nonempty'],['AVERAGE','Average'],['MIN','Minimum'],['MAX','Maximum'],
  ['COUNTNUMS','Count numbers'],['PRODUCT','Product'],['STDEV','StdDev · sample'],['STDEVP','StdDev · population'],
  ['VAR','Variance · sample'],['VARP','Variance · population']];
function pivotDimensions(source,fields,rows,totals,subtotals,layout){
  if(!fields.length||!rows.length)return [{items:[]}];
  const columns=fields.map(source.field),root=new Map();
  for(const y of rows){
    let group=root;
    for(const [j,x] of columns.entries()){
      const cell=source.cell(x,y),value=cell?.text||'',key=value.toUpperCase();
      if(!group.has(key)){
        const style=source.s.styles[ref(x,y)]||{};
        const numeric=cell?.type===1;
        const item={field:fields[j],value,...(cell?.type===4?{logical:true}:{}),label:!value?'(blank)':numeric?renderedValue(value,+value,style):value,numeric};
        if(cell?.groupId!=null)item.groupId=cell.groupId;
        if(numeric&&decimalFormat(style))item.format=decimalFormat(style);
        if(item.format&&Codec.SSF.is_date(item.format))item.date=true;
        group.set(key,{item,children:new Map()});
      }
      group=group.get(key).children;
    }
  }
  const list=[],compare=pivotOrderTree(root,source,fields,layout);
  const folded=new Set(layout?.spec.collapsed?.map(pivotFoldKey));
  const top=layout?.vertical&&layout.spec.subtotalTop;
  const headings=layout?.vertical&&pivotGrouped(layout.spec);
  function walk(group,parents){
    const ordered=[...group.values()];
    if(compare)ordered.sort(compare);
    else if(ordered[0]?.item.groupId!=null)ordered.sort((a,b)=>a.item.groupId-b.item.groupId);
    for(const {item,children} of ordered){
      const items=parents.concat(item);
      if(!children.size||folded.has(pivotFoldKey(item)))list.push({items});
      else{
        if(subtotals&&top)list.push({items});
        else if(headings)list.push({items,header:true,measure:-1});
        walk(children,items);
        if(subtotals&&!top)list.push(headings?{items,bottom:true}:{items});
      }
    }
  }
  walk(root,[]);
  if(totals)list.push({items:[]});
  return list;
}
function pivotOptions(view){
  const hasTotal=(axis,fields)=>!fields.length||axis.some(entry=>entry.measure!==-1&&!entry.items.length);
  const hasPartial=(axis,fields)=>axis.some(entry=>entry.items.length>0&&entry.items.length<fields.length);
  const rowTotals=hasTotal(view.cols,view.colFields),columnTotals=hasTotal(view.rows,view.rowFields);
  return {
    ...pivotReportOptions(view),byRow:pivotByRow(view),measurePosition:view.measurePosition,subtotalTop:!!view.subtotalTop,
    collapsed:structuredClone(view.collapsed||[]),sorts:structuredClone(view.sorts||[]),
    errorCaption:view.errorCaption,missingCaption:view.missingCaption,
    calculated:structuredClone(view.calculated||[]),fieldFilters:structuredClone(view.fieldFilters||[]),
    name:view.name,source:structuredClone(view.source),groups:structuredClone(view.groups||[]),values:structuredClone(view.values),pages:structuredClone(view.pages),
    rowFields:view.rowFields.slice(),colFields:view.colFields.slice(),expand:!!view.expand,
    pageFields:view.pageFields?.slice()||view.pages.map(p=>p.field),
    totals:rowTotals&&columnTotals,rowTotals,columnTotals,
    subtotals:view.subtotals??(hasPartial(view.rows,view.rowFields)||hasPartial(view.cols,view.colFields))
  };
}
function pivotFormula(source,view,measure,row,colGroup,x,y,slices){
  const {s,field,range:[l,t,,d],table}=source;
  const fieldRange=name=>{
    const j=(source.baseField||field)(name);
    return table?table.name+'['+escapeHeading(table.columns[j-l].name)+']':
      sheetPrefix(s.name)+absolute(j,t+1)+':'+absolute(j,d);
  };
  const plan=source.calculated?.get(measure.field.toUpperCase());
  function calculate(rowItems,columnItems,presence=false){
    const conditions=[],tests=[];
    let masked=false;
    function add(item,addr){
      if(source.literalLabels)addr=null;
      const group=source.group?.(item.field);
      if(group){
        tests.push(pivotGroupMask(fieldRange(group.g.field),group,item.groupId));
        masked=true;return;
      }
      const range=fieldRange(item.field);
      const literal=item.numeric&&numeric(item.value)?item.value:excelString(item.value);
      let test=addr||literal;
      if(!item.value)test='""';
      else if(!item.numeric&&(/[~?*]|^[<>=]/.test(item.value)||!addr))test=pivotCriterion(item.value);
      conditions.push(range,test);
      tests.push('('+range+'='+(addr&&item.value?addr:literal)+')');
    }
    const rp=row.measure>0?view.measurePosition??view.rowFields.length:null;
    const cp=colGroup.measure>0?view.measurePosition??view.colFields.length:null;
    // A filtered subtotal can refer to parent keys whose visible labels
    // sit above this row. Bind those keys to data, never to a blank label.
    const rowLabels=!source.literalLabels&&!pivotGrouped(view);
    for(const [j,item] of rowItems.entries())add(item,rowLabels&&item===row.items[j]&&
      (!view.repeatFields||view.repeatFields.includes(item.field)||j===view.rowFields.length-1)?
      '$'+col(view.range[0]+pivotAxisSlot(j,rp))+(y+1):null);
    for(const [j,item] of columnItems.entries())add(item,!source.literalLabels&&item===colGroup.items[j]?
      col(x)+'$'+(view.first[1]-view.colFields.length-Number(cp!=null)+pivotAxisSlot(j,cp)+1):null);
    for(const item of view.pages)add(item);
    for(const c of slices){
      masked=true;
      const group=source.group?.(c.field);
      if(group){
        if(!c.items?.length||c.items.some(i=>!Number.isSafeInteger(i.groupId)))
          throw Error('Refresh the grouped items in '+c.field+'.');
        const range=fieldRange(group.g.field);
        tests.push('('+c.items.map(i=>pivotGroupMask(range,group,i.groupId)).join('+')+')');
      }else tests.push(sliceMask(c,fieldRange(c.field)));
    }
    if(presence){
      if(masked)return 'SUMPRODUCT(1*'+tests.join('*')+')';
      return conditions.length?'COUNTIFS('+conditions.join(',')+')':'1';
    }
    function aggregate(name,fn='SUM'){
      const target=fieldRange(name);
      if(masked)return pivotMaskFormula(fn,target,tests);
      if(fn==='COUNT')return 'COUNTIFS('+[target,'"<>"',...conditions].join(',')+')';
      if(['COUNTNUMS','PRODUCT','STDEV','STDEVP','VAR','VARP'].includes(fn)){
        const data=tests.length?'FILTER('+target+','+tests.join('*')+',0)':target;
        if(fn==='COUNTNUMS')return 'SUMPRODUCT('+['--ISNUMBER('+target+')',...tests].join('*')+')';
        return 'IFERROR('+fn+'('+data+'),0)';
      }
      const expr=fn+(conditions.length?'IFS':'')+'('+[target,...conditions].join(',')+')';
      return fn==='AVERAGE'?'IFERROR('+expr+',0)':expr;
    }
    return plan?calculatedExpression(plan,aggregate):aggregate(measure.field,measure.aggregate);
  }
  const formula=pivotPresentation(view,measure,row.items,colGroup.items,calculate);
  return view.errorCaption==null?formula:'=IFERROR('+formula.slice(1)+','+excelString(view.errorCaption)+')';
}
function buildPivotLayout(spec,prior){
  const {name,source:origin,rowFields,colFields,pages,values,expand,totals,subtotals}=spec;
  if(!values.length||values.length>16||rowFields.length>8||colFields.length>8)
    throw Error('Use up to 8 row fields, up to 8 column fields and 1–16 values.');
  const filters=spec.pageFields||pages.map(item=>item.field);
  const dims=[...rowFields,...colFields,...filters];
  if(filters.length>126||pages.some(p=>!filters.includes(p.field))||new Set(dims.map(k=>k.toUpperCase())).size!==dims.length)
    throw Error('Use a different field for each row, column and filter.');
  if(new Set(values.map(v=>v.caption.toUpperCase())).size!==values.length)
    throw Error('Give each value a different summary or name.');
  const source=pivotSource({source:origin});
  if(expand&&!source.table)source.range[3]=Math.max(source.range[3],usedBounds(source.s).y);
  groupSource(source,spec.groups);
  for(const field of filters)source.field(field);
  const [l,t,r,d]=source.range;
  safeArea(l,t,r,d,1000000);
  if(t>=d)throw Error('Select a heading and at least one data row.');
  for(const v of values){
    if(!pivotCalcs.some(([key])=>v.aggregate===key)||!pivotAs.some(([key])=>(v.show||'normal')===key))
      throw Error('Edit the pivot and choose a supported calculation.');
  }
  const plans=source.calculated=calculatedFields(source.headings,spec.calculated);
  const inputs=values.flatMap(v=>{
    const plan=plans.get(v.field.toUpperCase());
    if(plan&&v.aggregate!=='SUM')throw Error('A calculated field always uses the sums of its source fields.');
    return plan?plan.fields:[v.field];
  });
  const fields=[...new Set([...rowFields,...colFields,...inputs])].map(source.field);
  if(!fields.length)fields.push(l);
  for(const plan of plans.values())if(source.group?.(plan.name))throw Error('A group already uses the name '+plan.name+'.');
  const slices=pivotActiveFilters(source,spec,prior);
  const ids=pivotSourceRows(source,pages,slices).filter(y=>fields.some(x=>source.cell(x,y)?.text));
  if(!ids.length&&!slices.length)throw Error('No source rows matched.');
  validatePivotLayout(spec);
  const vertical=pivotDimensions(source,rowFields,ids,spec.columnTotals??totals,subtotals,{spec,slices,vertical:true});
  const groups=pivotDimensions(source,colFields,ids,spec.rowTotals??totals,subtotals,{spec,slices});
  const multi=values.length>1,byRow=multi&&spec.byRow,count=vertical.length*groups.length*values.length;
  if(count>30000||count*(d-t)>30000000)throw Error('Choose fewer groups to limit the size of the pivot table.');
  const levels=(byRow?rowFields:colFields).length;
  const place=Number.isInteger(spec.measurePosition)?Math.max(0,Math.min(spec.measurePosition,levels)):levels;
  const rp=byRow?place:null,cp=multi&&!byRow?place:null;
  const rows=pivotRowLines(vertical,rp,values,spec);
  const cols=cp!=null?pivotMeasures(groups,place,values):groups;
  if(rows.length*cols.length>30000)throw Error('Choose fewer groups to limit the size of the pivot table.');
  const [x0,y0]=prior?.range||spec.at||[0,0];
  const headerRows=colFields.length+Number(cp!=null);
  const head=Math.max(1,headerRows,prior&&!prior.managed?prior.first[1]-y0:1);
  const first=[x0+pivotRowColumns(spec,rp),y0+head],range=[x0,y0,first[0]+cols.length-1,first[1]+rows.length-1];
  safeArea(...range);
  const view={name,source:{...origin,range:source.range},rows,cols,pages,values,rowFields,colFields,
    pageFields:filters.slice(),first,range,expand,managed:true,...pivotReportOptions(spec)};
  if(multi)view.measurePosition=place;
  if(spec.subtotalTop)view.subtotalTop=true;
  view.subtotals=!!subtotals;
  if(spec.collapsed?.length)view.collapsed=structuredClone(spec.collapsed);
  if(spec.sorts?.length)view.sorts=structuredClone(spec.sorts);
  if(spec.groups?.length)view.groups=structuredClone(spec.groups);
  if(spec.calculated?.length)view.calculated=structuredClone(spec.calculated);
  if(spec.fieldFilters?.length)view.fieldFilters=structuredClone(spec.fieldFilters);
  if(spec.errorCaption!=null)view.errorCaption=spec.errorCaption;
  if(spec.missingCaption)view.missingCaption=spec.missingCaption;
  const width=range[2]-x0+1,height=range[3]-y0+1,styles={},data=seq(height).map(()=>Array(width).fill(''));
  const heading={bg:'#53212b',bold:true,color:'#ffffff'},bold={bold:true,bg:'#f7f4ef',color:'#3b2326'};
  const total={bg:'#ffe6e8',bold:true,color:'#38131b'};
  const label=(item,x,y)=>{
    if(!item)return;
    data[y-y0][x-x0]=item.numeric?item.value:excelLiteral(item.label);
    if(item.format)styles[ref(x,y)]={numFmt:item.format};
  };
  pivotRowHead(view,data,head,rp);
  for(const [j,entry] of cols.entries()){
    const x=first[0]+j,v=values[(entry.measure||1)-1];
    const start=first[1]-headerRows;
    for(const [k,item] of entry.items.entries())label(item,x,start+pivotAxisSlot(k,cp));
    if(colFields.length>entry.items.length)data[start+pivotAxisSlot(entry.items.length,cp)-y0][x-x0]=entry.items.length?'Total':excelLiteral(view.grandCaption);
    if(cp!=null)data[start+cp-y0][x-x0]=excelLiteral(v.caption);
    else if(!colFields.length)data[head-1][x-x0]=byRow?pivotGrouped(view)?'':excelLiteral(view.grandCaption):excelLiteral(v.caption);
  }
  for(let y=y0;y<first[1];y++)for(let x=x0;x<=range[2];x++){
    const id=ref(x,y);styles[id]={...styles[id],...heading};
  }
  for(const [i,row] of rows.entries()){
    const y=first[1]+i,summary=row.items.length<rowFields.length;
    pivotWriteRow(view,i,row,rp,data,styles,label,bold,total);
    if(row.measure===-1)continue;
    for(const [j,group] of cols.entries()){
      const x=first[0]+j,v=values[(row.measure||group.measure||1)-1];
      const formula=pivotFormula(source,view,v,row,group,x,y,slices);
      if(formula.length>8192)throw Error('Choose fewer filter values to fit this PivotTable formula.');
      data[y-y0][x-x0]=formula;
      const st=summary||group.items.length<colFields.length?{...total}:{};
      const plan=plans.get(v.field.toUpperCase());
      const sample=!plan&&source.s.styles[ref(source.field(v.field),ids[0]??t+1)];
      const numberFormat=v.format||pivotNumberFormat(v.show,plan?.format||(!v.aggregate.startsWith('COUNT')&&sample&&decimalFormat(sample)));
      if(numberFormat)st.numFmt=numberFormat;
      if(Object.keys(st).length)styles[ref(x,y)]=st;
    }
  }
  return {view,data,styles,width,height,groups:ids.length};
}

// This function participates in its caller's undo transaction. A slicer can
// rebuild several reports, even when none of them is on the active sheet.
function replacePivot(dest,layout,prior){
  const {view,data,styles}=layout;
  const [l,t,r,d]=view.range;
  if(dest.tables?.some(table=>overlap(table.range,view.range))||dest.pivotViews?.some(v=>v!==prior&&overlap(v.range,view.range))||
    dest.whatIf?.some(t=>overlap(t.range,view.range))||dest.query&&overlap([0,0,dest.query.width-1,dest.query.height-1],view.range)||
    dest.merges?.some(m=>overlap(m,view.range)&&!inRect(m[2],m[3],prior.range))||usedBounds(dest).spills.some(spill=>overlap(spill,view.range)))
    throw Error('Move the range that overlaps the refreshed PivotTable.');
  safeArea(...prior.range);
  for(let y=t;y<=d;y++)for(let x=l;x<=r;x++){
    if(!inRect(x,y,prior.range)&&(dest.rows[y]?.[x]||dest.notes?.[ref(x,y)]||dest.links?.[ref(x,y)]||
      dest.threads?.[ref(x,y)]||dest.pictures?.[ref(x,y)]))
      throw Error('Move existing data at '+ref(x,y)+' to make room for the pivot.');
  }
  for(let y=t;y<=prior.range[3];y++)for(let x=l;x<=prior.range[2];x++){
    put(dest,x,y,'');delete dest.styles[ref(x,y)];
  }
  if(dest.merges)dest.merges=dest.merges.filter(m=>!overlap(m,prior.range));
  for(let y=t;y<=d;y++)for(let x=l;x<=r;x++)put(dest,x,y,data[y-t][x-l]);
  Object.assign(dest.styles,styles);
  if(prior.live){
    delete dest.pivot;(dest.pivotViews??=[]).push(view);
  }else{
    const index=dest.pivotViews.indexOf(prior);
    if(index===-1)throw Error('This report has moved. Reselect it before refreshing.');
    dest.pivotViews[index]=view;
  }
  updatePivotLinks(dest,prior.name,view.name);
}
function updatePivotLinks(dest,oldName,newName){
  if(newName===oldName)return;
  renameSliceReport(dest.name,oldName,newName);
  for(const tab of book.sheets)for(const p of tab.plots||[])
    if(chartSource(tab,p)===dest&&p.pivot===oldName)p.pivot=newName;
}
function pivotColumnSizes({view,width,height,data}){
  const widths={},[l,t]=view.range;
  for(let x=0;x<width;x++){
    let n=0;
    const label=l+x<view.first[0];
    for(let y=0;y<(label?Math.min(64,height):view.first[1]-t);y++)n=Math.max(n,data[y][x].length);
    const extra=view.reportLayout==='compact'&&label?Math.min(175,view.indent*Math.max(0,view.rowFields.length-1+Number(pivotByRow(view)))*23):0;
    widths[l+x]=Math.min(360,Math.max(130,n*9+42)+extra);
  }
  return widths;
}
function putPivot(layout,prior,fromFields=false){
  const {view,data,styles,groups}=layout;
  if(!prior){
    const dest=sheet(uniqueName('Pivot'),data);
    Object.assign(dest,{widths:pivotColumnSizes(layout),styles,pivotViews:[view],freezeRows:view.first[1],freezeCols:view.first[0]});
    add(dest);
  }else change(()=>{
    const dest=current();
    replacePivot(dest,layout,prior);
    if(fromFields){
      // Fit new columns created by moving a field, keeping existing widths.
      dest.widths??={};
      for(const [x,n] of Object.entries(pivotColumnSizes(layout)))dest.widths[x]??=n;
    }
  });
  if(!fromFields)notice((prior?'Refreshed ':'Created ')+view.name+' · '+groups+' source rows');
}
function refreshPivot(prior){
  if(prior.filterOnly)return pivotFilterPanel(prior);
  putPivot(buildPivotLayout(pivotOptions(prior),prior),prior);
}
function selectedPivot(){
  const list=model.pivots?.[book.index]||[];
  return pivotAt()||(list.length===1&&(list[0].managed||list[0].live)?list[0]:null);
}

// Attach live formulas to a saved Excel layout. The visible labels can be
// repeated, merged or suppressed, so use the cache keys as criteria. Users
// can still request a full refresh when the source gains new categories.
function pivotCellFormulas(view){
  const {source,slices}=pivotFilterSource(view),formulas=[];
  const count=view.rows.length*view.cols.length;
  if(count>30000||count*(source.range[3]-source.range[1])>30000000)
    throw Error('Choose fewer groups to limit the size of the pivot table.');
  source.literalLabels=true;
  for(const [i,row] of view.rows.entries())for(const [j,column] of view.cols.entries()){
    const x=view.first[0]+j,y=view.first[1]+i;
    const hit=pivotIntersection(view,x,y);
    if(!hit)continue;
    const m=hit.measure;
    if(!m||!pivotCalcs.some(([k])=>k===m.aggregate)||!pivotAs.some(([k])=>k===(m.show||'normal')))
      throw Error('Edit the pivot and choose a supported calculation.');
    const formula=pivotFormula(source,view,m,row,column,x,y,slices);
    if(formula.length>8192)throw Error('Choose fewer filter values to fit this PivotTable formula.');
    formulas.push({x,y,formula});
  }
  return formulas;
}
function recalculatePivot(view){
  const dest=current();
  if(!dest.pivotViews?.includes(view)||view.filterOnly)throw Error('Select a PivotTable with values.');
  requireUnprotected(dest);
  const cells=pivotCellFormulas(view);
  const bounds=[...view.first,...view.range.slice(2)];
  if(dest.tables?.some(t=>overlap(t.range,bounds))||dest.merges?.some(r=>overlap(r,bounds))||
      usedBounds(dest).spills.some(r=>overlap(r,bounds)))throw Error('Move tables, merges and spill ranges out of the result cells first.');
  change(()=>{
    for(const {x,y,formula} of cells)put(dest,x,y,formula);
    view.managed=true;
  });
  notice('Recalculated '+cells.length.toLocaleString('en-US')+' values in '+view.name+'.');
}
