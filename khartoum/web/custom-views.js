'use strict';
// A view owns presentation and filter criteria. Keep the data and formulas
// live. Store a sheet's part beside the sheet so renames and moves are safe.
const viewDisplay=['zoom','split','freezeRows','freezeCols','hideGrid','hideZeros','showFormulas','pageBreakPreview','normalZoom','breakZoom'];
const viewVisibility=['hiddenCols','hiddenRows','autoFilter','filters'];
const viewPrinting=['print','page'];
function viewSheets(source=book){return source.sheets.filter(s=>!s.chartSheet)}
function viewPart(s,id){return s.customViews?.find(v=>v.id===id)}
function viewHome(id,source=book){return source.sheets.find(s=>viewPart(s,id)?.active)}
function checkCustomView(item){
  const ok=value=>{if(!value)throw Error('Invalid custom view.')};
  const point=p=>Array.isArray(p)&&p.length===2&&p.every((v,i)=>Number.isInteger(v)&&v>=0&&v<(i?maxRows:maxCols));
  ok(item&&point(item.cell)&&point(item.topLeft));
  ok(Array.isArray(item.ranges)&&item.ranges.length&&item.ranges.length<=4096);
  let count=0;
  for(const range of item.ranges){
    ok(Array.isArray(range)&&range.length===4);safeArea(...range,Number.MAX_SAFE_INTEGER);
    count+=(range[2]-range[0]+1)*(range[3]-range[1]+1);
  }
  ok(item.ranges.length===1||count<=blockLimit);
  for(const key of ['active','hideGrid','hideZeros','showFormulas','pageBreakPreview','hideOutline'])
    ok(item[key]==null||typeof item[key]==='boolean');
  for(const key of ['zoom','normalZoom','breakZoom'])ok(item[key]==null||Number.isInteger(item[key])&&item[key]>=10&&item[key]<=400);
  const tables=item.tableFilters||[];
  ok(Array.isArray(tables)&&tables.every(t=>typeof t?.name==='string'&&Array.isArray(t.filters)));
  const s=sheet('Custom view',[]);
  for(const key of [...viewVisibility,...viewDisplay,...viewPrinting])if(item[key]!=null)s[key]=item[key];
  s.tables=tables;s.savedFilterRows=item.advancedHidden;
  validatePage(s);validateSheetMetadata(s);
  if(item.folds)validateOutline({outline:item.folds});
}
function validateCustomViews(source){
  const views=source.customViews||[],ids=new Set(),names=new Set();
  if(!Array.isArray(views)||views.length>1024)throw Error('Invalid collection of custom views.');
  for(const v of views){
    if(!v||typeof v.name!=='string'||!v.name.trim()||v.name.length>255||names.has(v.name.toUpperCase())||
       !/^\{[A-F0-9]{8}(?:-[A-F0-9]{4}){3}-[A-F0-9]{12}\}$/.test(v.id)||!/[1-9A-F]/.test(v.id)||ids.has(v.id)||
       typeof v.print!=='boolean'||typeof v.hidden!=='boolean')throw Error('Invalid or duplicate custom view.');
    names.add(v.name.toUpperCase());ids.add(v.id);
  }
  const homes=new Set();
  for(const s of source.sheets){
    if(s.customViews==null)continue;
    const seen=new Set();
    if(s.chartSheet||!Array.isArray(s.customViews))throw Error('Invalid custom sheet views.');
    for(const part of s.customViews){
      if(!ids.has(part?.id)||seen.has(part.id)||part.active&&homes.has(part.id))throw Error('Invalid custom view reference.');
      checkCustomView(part);seen.add(part.id);if(part.active)homes.add(part.id);
    }
  }
  if(ids.size!==homes.size)throw Error('Custom view has no active worksheet.');
}
function viewPosition(){
  const ranges=activeAreas()?.rectangles;
  if(activeAreas()&&!ranges)throw Error('Select fewer areas to store this view.');
  return {cell:[a.x,a.y],ranges:ranges||[selectionLimits()],topLeft:[firstVisibleIndex(gridState.x),firstVisibleIndex(gridState.y)]};
}
function captureViewPart(s,info){
  const active=s===current();
  const position=active?viewPosition():tabPositions.get(s)?.position||{cell:[0,0],ranges:[[0,0,0,0]],topLeft:[0,0]};
  const {cell,ranges,topLeft}=position;
  const part={id:info.id,active,cell,ranges,topLeft};
  for(const k of viewDisplay)if(s[k]!=null)part[k]=s[k];
  if(s.freeze&&part.freezeRows==null)part.freezeRows=1;
  if(s.outline?.hidden)part.hideOutline=true;
  if(info.hidden){
    for(const k of viewVisibility)if(s[k]!=null)part[k]=s[k];
    if(sheetFilters(s).length)part.filters=sheetFilters(s);
    if(s.advanced?.hidden)part.advancedHidden=s.advanced.hidden;
    if(s.outline)part.folds={rows:outlineGroups(s,'y'),columns:outlineGroups(s,'x')};
    const tables=(s.tables||[]).filter(t=>t.filters?.length).map(t=>({name:t.name,filters:t.filters}));
    if(tables.length)part.tableFilters=tables;
  }
  if(info.print){
    part.print=printPreferences(s);
    if(s.page)part.page=s.page;
  }
  checkCustomView(part);return structuredClone(part);
}
function removeCustomView(id,source=book){
  for(const o of [source,...source.sheets])if(o.customViews){
    o.customViews=o.customViews.filter(v=>v.id!==id);
    if(!o.customViews.length)delete o.customViews;
  }
}
function saveCustomView(name,print=true,hidden=true,replace=null){
  if(current().chartSheet)throw Error('Choose a worksheet before saving a view.');
  name=name.trim();
  if(!name||name.length>255||/[\x00-\x1f]/.test(name))throw Error('Enter a view name of 1–255 characters.');
  const list=book.customViews||[];
  if(!replace&&list.length>=1024)throw Error('Remove a view before adding another.');
  if(list.some(v=>v.id!==replace&&v.name.toUpperCase()===name.toUpperCase()))throw Error('A view with that name already exists.');
  const info={name,print,hidden,id:replace||reviewId()};
  const parts=viewSheets().map(s=>[s,captureViewPart(s,info)]);
  change(()=>{
    const n=replace?list.findIndex(v=>v.id===replace):list.length;
    if(replace)removeCustomView(replace);
    (book.customViews??=[]).splice(n,0,info);
    for(const [s,part] of parts)(s.customViews??=[]).push(part);
  },true);
  notice('Saved view · '+name);
  return info.id;
}
function applyViewSettings(s,part,info){
  const copy=structuredClone(part);
  const keys=[...viewDisplay,...info.hidden?viewVisibility:[],...info.print?viewPrinting:[]];
  for(const k of keys){
    if(copy[k]!=null)s[k]=copy[k];else delete s[k];
  }
  delete s.freeze;
  if(s.outline){
    if(copy.hideOutline)s.outline.hidden=true;else delete s.outline.hidden;
  }
  if(!info.hidden)return;
  delete s.filter;delete s.savedFilterRows;
  if(s.advanced){
    if(copy.advancedHidden)s.advanced.hidden=copy.advancedHidden;else delete s.advanced.hidden;
  }
  for(const axis of ['x','y']){
    const groups=copy.folds?.[outlineKey(axis)]||[];
    for(const span of outlineGroups(s,axis)){
      const match=groups.find(other=>span.slice(0,3).every((n,i)=>n===other[i]));
      if(match)span[3]=match[3];
    }
  }
  for(const table of s.tables||[]){
    const rules=copy.tableFilters?.find(t=>t.name===table.name)?.filters.filter(r=>r.x>=table.range[0]&&r.x<=table.range[2]);
    if(rules?.length)table.filters=rules;else delete table.filters;
  }
}

function restoreViewPosition(position){
  const [x,y]=position.cell,[l,t,r,d]=position.ranges[0];
  const [left,top]=position.topLeft;
  const expand=cols<left+40||rows<top+100;
  if(expand){
    cols=Math.min(maxCols,Math.max(cols,left+40));rows=Math.min(maxRows,Math.max(rows,top+100));applyGridMetrics();
  }
  const offset=(axis,n)=>Math.max(0,(axis.start(n)-axis.leading)/axis.ratio*gridState.scale);
  view.scrollTo(offset(gridState.x,left),offset(gridState.y,top));showWindow();
  if(position.ranges.length>1){
    const ids=new Set();
    for(const range of position.ranges)areaRange(range,(x,y)=>{if(selectableCell(current(),x,y))ids.add(selectionKey(x,y))});
    if(ids.size)selectAreas(ids,selectionKey(x,y),false,true);
  }else if(!l&&r===maxCols-1&&!t&&d===maxRows-1)selectBand('both',0);
  else if(!l&&r===maxCols-1)selectBand('y',t,d,{x,y});
  else if(!t&&d===maxRows-1)selectBand('x',l,r,{x,y});
  else if(l!==r||d!==t)holdRectangle([l,t,r,d],{x,y});
  else highlight();
}
function showCustomView(id){
  const info=book.customViews?.find(v=>v.id===id),home=viewHome(id);
  if(!info||!home)throw Error('This view is no longer available.');
  if(home.hidden)throw Error('Unhide “'+home.name+'” to open this view.');
  const part=viewPart(home,id);
  if(!selectableCell(home,...part.cell))throw Error('This view selects a protected cell on “'+home.name+'”.');
  change(()=>{
    for(const s of viewSheets()){
      const item=viewPart(s,id);if(!item)continue;
      applyViewSettings(s,item,info);
    }
    book.index=book.sheets.indexOf(home);delete book.selectedSheets;
    const [x,y]=part.cell;a={x,y};b={x,y};rows=400;cols=32;
  });
  for(const s of viewSheets()){
    const position=viewPart(s,id);if(!position||s===home)continue;
    const [x,y]=position.cell;
    const {cell,ranges,topLeft}=position;
    tabPositions.set(s,{position:{cell,ranges,topLeft},a:{x,y},b:{x,y},restore:true});
  }
  restoreViewPosition(part);
  $('tabs').querySelector('.on')?.scrollIntoView({block:'nearest',inline:'nearest'});
  notice('Showing '+info.name+' · '+home.name);
}
function shiftCustomViews(s,{horizontal,index,shift,shiftedRange,shiftBoundary,span}){
  const axis=horizontal?0:1,max=horizontal?maxCols:maxRows;
  const key=horizontal?'hiddenCols':'hiddenRows',fixed=horizontal?'freezeCols':'freezeRows';
  const move=pair=>{
    if(!span||span.moves(...pair))pair[axis]=Math.min(max-1,shift(pair[axis])??index);
  };
  const moveIds=ids=>ids.map(shift).filter(i=>i!=null&&i<max);
  shiftSplit(s.split,move);
  for(const p of s.customViews||[]){
    shiftSplit(p.split,move);
    move(p.cell);move(p.topLeft);
    p.ranges=p.ranges.map(shiftedRange).filter(Boolean);
    if(!p.ranges.length)p.ranges=[[...p.cell,...p.cell]];
    if(span){
      if(p.page?.areas)p.page.areas=p.page.areas.map(shiftedRange).filter(Boolean);
    }else{
      if(p[key])p[key]=moveIds(p[key]);
      if(!horizontal&&p.advancedHidden)p.advancedHidden=moveIds(p.advancedHidden);
      if(p[fixed]>index)p[fixed]=Math.min(max,shiftBoundary(p[fixed]));
      if(p.page)shiftPage(p.page,horizontal,shiftedRange,shift);
      if(p.folds)shiftOutline({outline:p.folds},horizontal,shiftedRange);
    }
    if(p.autoFilter)p.autoFilter=shiftedRange(p.autoFilter);
    if(horizontal&&!span)for(const o of [p,...p.tableFilters||[]]){
      if(o.filters)o.filters=o.filters.map(f=>({...f,x:shift(f.x)})).filter(f=>f.x!=null&&f.x<max);
    }
  }
}
function customViewForm(existing){
  const ui=panel(existing?'Update view':'Add a view',existing?'Update':'Save view',()=>{
    saveCustomView(name.value,print.el.checked,hidden.el.checked,existing?.id);
  });
  const name=textInput('View name',existing?.name||''),print=checkBox('Print settings',existing?.print!==false);
  name.maxLength=255;
  const hidden=checkBox('Hidden rows, columns and filters',existing?.hidden!==false);
  const preview=group(element('strong','',current().name),element('span','',selectionAddress(selectionLimits())+' · '+zoom+'%'));
  ui.content.append(labelled('View name',[name]),preview,
    element('p','','Keep each sheet’s zoom, panes, display and selection. Showing the view returns to this worksheet.'),
    labelled('Include in view',[print.row,hidden.row]));
  if(book.sheets.some(s=>s.tables?.length))ui.content.append(element('small','','Excel disables Custom Views in workbooks with tables. You can still use this view here.'));
  ui.open(name);
}
function customViewsDialog(){
  if(!book.customViews?.length)return customViewForm();
  const views=book.customViews;
  const ui=panel('Custom views','Show',()=>showCustomView(list.value));
  const list=selectInput('Saved views',views.map(v=>[v.id,v.name]));
  list.size=Math.min(8,Math.max(4,views.length));
  ui.dialog.classList.add('custom-views');
  const detail=element('div','view-detail');
  const selected=()=>views.find(v=>v.id===list.value);
  const show=()=>{
    const item=selected(),s=viewHome(item.id),p=viewPart(s,item.id);
    const flags=[item.hidden?'Filters and visibility':'',item.print?'Print settings':''].filter(Boolean);
    const count=viewSheets().filter(s=>viewPart(s,item.id)).length;
    detail.replaceChildren(element('strong','',s.name+' · '+ref(...p.cell)+' · '+(p.zoom||100)+'%'),
      element('small','',[count+(count===1?' sheet':' sheets'),...flags].join(' · ')));
    ui.message.textContent='';
  };
  const edit=replace=>{ui.dialog.close();customViewForm(replace?selected():null)};
  const remove=()=>{
    const item=selected();ui.dialog.close();change(()=>removeCustomView(item.id),true);
    notice('Deleted '+item.name+' · Undo to restore it');
  };
  list.onchange=show;list.ondblclick=()=>ui.form.requestSubmit();list.selectedIndex=0;show();
  ui.content.append(labelled('Saved views',[list]),detail,group(action('Add…',()=>edit(false),'outline','Plus'),
    action('Update from current…',()=>edit(true),'outline','Pencil'),flexSpace(),action('Delete',remove,'outline','Trash2')));
  ui.open(list);
}
