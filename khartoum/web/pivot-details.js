"use strict";
function pivotSource(view){
  const i=book.sheets.findIndex(tab=>tab.name===view.source.sheet);
  if(i<0)throw Error('The pivot source sheet is unavailable.');
  const s=book.sheets[i],range=pivotSourceRange(s,view.source),[l,t,r,d]=range;
  safeArea(l,t,r,d,1000000);
  const table=s.tables?.find(t=>t.name===view.source.table);
  const headings=[],fields=new Map();
  const cell=(x,y)=>model.getCell(i,y+1,x+1);
  for(let x=l;x<=r;x++){
    const name=table?.columns[x-l]?.name||cell(x,t)?.text||col(x);
    if(fields.has(name.toUpperCase()))throw Error('Give each source column a unique heading.');
    fields.set(name.toUpperCase(),x);
    headings.push(name);
  }
  const field=name=>{
    const x=fields.get(name.toUpperCase());
    if(x==null)throw Error('The pivot source no longer has a “'+name+'” column.');
    return x;
  };
  return groupSource({i,s,range,headings,cell,field,table},view.groups);
}
function pivotSourceRows(source,items,slices=[]){
  const active=sliceTests(source,slices);
  const {range:[,t,,d],field,cell,table}=source;
  const tests=items.map(item=>[field(item.field),item.value.toUpperCase()]);
  const rows=[];
  for(let y=table?tableBody(table)[1]:t+1;y<=d;y++){
    if(active.every(test=>test(y))&&tests.every(([x,value])=>(cell(x,y)?.text||'').toUpperCase()===value))rows.push(y);
  }
  return rows;
}
function pivotLiteral(cell){
  if(!cell)return '';
  return cell.type===2?excelLiteral(cell.text):cell.text;
}
function showPivotDetails(view=pivotAt(),x=a.x,y=a.y){
  const hit=view?.filterOnly?{items:[]}:pivotIntersection(view,x,y);
  if(!hit)throw Error('Select a value inside the PivotTable.');
  const {source,slices}=pivotFilterSource(view),{s,range:[l,,r],cell,headings}=source;
  const rows=pivotSourceRows(source,[...view.pages,...hit.items],slices);
  if(!rows.length)throw Error('No current source records match this value.');
  safeArea(0,0,r-l,rows.length);
  const dest=sheet(uniqueName('Details'),[headings.map(excelLiteral)]);
  dest.tables=[{name:newTableName('Details'),header:true,totals:false,stripes:true,style:'TableStyleMedium3',
    range:[0,0,r-l,rows.length],columns:headings.map(name=>({name}))}];
  dest.freezeRows=1;dest.widths={};dest.heights={0:34};
  for(let j=0;j<headings.length;j++)
    dest.widths[j]=Math.min(360,Math.max(126,s.widths?.[l+j]||0,headings[j].length*9+44));
  for(const y of rows){
    const row=[];
    for(let x=l;x<=r;x++){
      const value=cell(x,y),style=s.styles[ref(x,y)];
      row.push(pivotLiteral(value));
      if(value?.type===1&&style&&decimalFormat(style))dest.styles[ref(x-l,dest.rows.length)]={numFmt:decimalFormat(style)};
      const picture=value?.rich?.picture?.key;
      if(picture)(dest.pictures??={})[ref(x-l,dest.rows.length)]=picture;
      const runs=s.runs?.[ref(x,y)];
      if(runs)(dest.runs??={})[ref(x-l,dest.rows.length)]=structuredClone(runs);
      const guide=s.readings?.[ref(x,y)];
      if(guide)(dest.readings??={})[ref(x-l,dest.rows.length)]=structuredClone(guide);
    }
    dest.rows.push(row);
  }
  add(dest);
  notice('Copied '+rows.length+' matching source row'+(rows.length===1?'':'s')+' · Values only');
}
function pivotDetailItems(x=a.x,y=a.y){
  const view=pivotAt(x,y);
  if(!view)return [];
  const actions=[['Pivot fields…',()=>pivotInspector(view,x,y),'TableProperties']];
  const hit=pivotLabelHit(view,x,y);
  if(hit){
    const title=hit.folded?'Expand':'Collapse',icon=hit.folded?'Plus':'Minus';
    actions.unshift([title+' item',()=>togglePivotItem(hit),icon],[title+' entire field',()=>togglePivotItem(hit,true),icon]);
  }
  if(!view.live&&!view.filterOnly)actions.push(['Recalculate pivot values',()=>recalculatePivot(view),'RefreshCw']);
  if(view.pageFields?.length)actions.push(['Show report filter pages…',()=>pivotPagesPanel(view),'NotebookTabs']);
  if(view.filterOnly||pivotIntersection(view,x,y))actions.unshift(['Show details',()=>showPivotDetails(view,x,y),'ListFilter']);
  return actions;
}
function pivotInspector(view,x,y){
  if(view.filterOnly)return pivotFilterPanel(view);
  const hit=pivotIntersection(view,x,y);
  const p=panel('Pivot fields',hit?'Show details':null,()=>showPivotDetails(view,x,y));
  p.dialog.classList.add('pivot-fields');
  const addLine=(title,items)=>{
    if(!items.length)return;
    const row=element('div','pivot-lane');
    for(const text of items)row.append(element('span','',text));
    p.content.append(labelled(title,[row]));
  };
  const {source,range}=view;
  const main=element('div','pivot-location');
  const sourceName=source.table||source.sheet+'!'+selectionAddress(source.range);
  main.append(element('strong','',view.name),element('small','',sourceName+' → '+selectionAddress(range)));
  p.content.append(main);
  addLine('Rows',view.rowFields);
  addLine('Columns',view.colFields);
  addLine('Filters',(view.pageFields||view.pages.map(p=>p.field)).map(field=>{
    const item=view.pages.find(p=>p.field===field);
    return field+' · '+(item?.label??item?.value??'(All)');
  })
    .concat((view.fieldFilters||[]).map(f=>pivotFilterLabel(f,view.values))));
  addLine('Values',view.values.map(v=>v.caption));
  addLine('Calculated fields',(view.calculated||[]).map(v=>v.name+' = '+v.formula));
  if(hit){
    const cell=element('div','pivot-focus');
    cell.append(element('small','',hit.items.map(i=>i.label??i.value).join(' / ')||'Grand total'),
      element('b','',renderedValue(valueAt(x,y),numberAt(x,y),styleAt(x,y))),
      element('code','','='+pickedPivotReference(ref(x,y),ref(x,y),'','=',true)));
    p.content.append(cell,element('small','','Show details copies matching rows from the current source to a new worksheet.'));
  }
  const goto=action('View source',()=>{
    const i=book.sheets.findIndex(t=>t.name===source.sheet);
    if(i<0||book.sheets[i].hidden){p.message.textContent='The source sheet is hidden or unavailable.';return}
    p.dialog.close();switchTo(i);selectRect(pivotSourceRange(current(),source));revealCell(a.x,a.y);
  });
  if(!view.live)p.footer.prepend(action('Recalculate values',()=>{attempt(()=>{recalculatePivot(view);p.dialog.close()})},'outline'));
  p.footer.prepend(goto,action('Arrange fields',()=>{
    p.dialog.close();attempt(()=>pivotFieldsPanel(view));
  },'outline'));p.open();
}
