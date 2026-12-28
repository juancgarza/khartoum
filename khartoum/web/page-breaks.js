'use strict';
// Keep the print scale independent of the zoom for each worksheet view.
function toggleBreakPreview(){
  const s=current();
  if(s.chartSheet)throw Error('Select a worksheet to adjust page breaks.');
  const next=s.pageBreakPreview?s.normalZoom||100:s.breakZoom||60;
  if(s.pageBreakPreview){
    s.breakZoom=zoom;delete s.pageBreakPreview;delete s.normalZoom;
  }else{
    s.normalZoom=zoom;s.pageBreakPreview=true;
  }
  scale(next);
  if(!gridState.x.hidden(a.x)&&!gridState.y.hidden(a.y))revealCell(a.x,a.y);
  focusGrid();
}
function editPrintAreas(action){
  const s=current();
  if(s.chartSheet)throw Error('Select a worksheet to set a print area.');
  const areas=action==='add'?structuredClone(s.page?.areas||[]):[];
  for(let range of action==='clear'?[]:selectionAreas()){
    safeArea(...range,Number.MAX_SAFE_INTEGER);
    // Merge rectangles only when their union is rectangular. Nonadjacent
    // selections print on separate pages in the order they were added.
    for(let i=areas.length-1;i>=0;i--){
      const [l,t,r,d]=areas[i],[x,y,z,w]=range;
      if(l===x&&r===z&&y<=d+1&&w>=t-1||t===y&&d===w&&x<=r+1&&z>=l-1||
         x<=l&&y<=t&&z>=r&&w>=d||l<=x&&t<=y&&r>=z&&d>=w){
        range=[Math.min(l,x),Math.min(t,y),Math.max(r,z),Math.max(d,w)];
        areas.splice(i,1);
      }else if(overlap(range,areas[i]))throw Error('Print areas overlap. Select adjacent cells or another separate area.');
    }
    areas.push(range);
  }
  change(()=>{
    const page=s.page??={};
    if(areas.length)page.areas=areas;else delete page.areas;
    validatePage(s);
  },true);
  notice(areas.length===0?'Print area cleared':areas.length===1?'Print area · '+selectionAddress(areas[0]):areas.length+' print areas');
  focusGrid();
}
const breakKey=axis=>axis==='x'?'colBreaks':'rowBreaks';
const breakLabel=(axis,n)=>axis==='x'?'column '+col(n):'row '+(n+1);
function breakOnAxis(s,axis,n,add){
  const page=s.page??={},key=breakKey(axis);
  const next=new Set(page[key]||[]);
  if(add){
    if(n<=0||n>=(axis==='x'?maxCols:maxRows))throw Error('Insert a break after the first '+(axis==='x'?'column.':'row.'));
    if((s.merges||[]).some(r=>axis==='x'?r[0]<n&&n<=r[2]:r[1]<n&&n<=r[3]))
      throw Error('A page break cannot split a merged cell.');
    const titles=page[axis==='x'?'columns':'rows'];
    if(titles&&printPreferences(s).repeat&&n>titles[0]&&n<=titles[1])throw Error('A page break cannot split repeated print titles.');
    next.add(n);
  }else next.delete(n);
  if(next.size)page[key]=[...next].sort((a,b)=>a-b);else delete page[key];
}
function useBreakScale(s,scale){
  const percent=Math.min(400,Math.floor(scale*100+1e-7));
  if(percent<10)throw Error('That page would need a print scale below 10%. Choose a closer break.');
  s.print={...printPreferences(s),fit:'actual'};
  if(percent!==100)(s.page??={}).scale=percent;else if(s.page)delete s.page.scale;
}
function editCellBreak(action,which){
  const s=current();
  if(s.chartSheet)throw Error('Select a worksheet to adjust page breaks.');
  const [x,y]=selectionLimits(),where={x,y};
  const add=action==='add',reset=action==='reset';
  const axes=(which?[which]:['x','y']).filter(k=>where[k]>0&&(add||s.page?.[breakKey(k)]?.includes(where[k])));
  if(!reset&&!axes.length)throw Error(add?'Select a cell below or to the right of A1.':'There is no manual break at this selection.');
  const prefs=printPreferences(s);
  change(()=>{
    if(reset){
      if(s.page){delete s.page.rowBreaks;delete s.page.colBreaks}
      return;
    }
    if(add&&(prefs.fit==='page'||prefs.fit==='width'&&axes.includes('x'))){
      const plan=pageLayerState?.plan;
      const scale=plan?.pages.find(p=>p.area&&inRect(x,y,p.area))?.scale;
      useBreakScale(s,scale||1);
    }
    for(const axis of axes)breakOnAxis(s,axis,where[axis],add);
    validatePage(s);
  },true);
  notice(reset?'Page breaks reset':(add?'Added':'Removed')+' break before '+axes.map(k=>breakLabel(k,where[k])).join(' and '));
  focusGrid();
}
function breakActions(el){
  const s=current(),[x,y]=selectionLimits();
  popup(el,[
    ...(x||y?[['Insert page break',()=>editCellBreak('add'),'Plus']]:[]),
    ...(y?[['Break before row '+(y+1),()=>editCellBreak('add','y'),'Rows3']]:[]),
    ...(x?[['Break before column '+col(x),()=>editCellBreak('add','x'),'Columns3']]:[]),
    ...(s.page?.rowBreaks?.includes(y)||s.page?.colBreaks?.includes(x)?[['Remove page break',()=>editCellBreak('remove'),'Minus']]:[]),
    ['Reset all page breaks',()=>editCellBreak('reset'),'RotateCcw'],
    ['Page setup…',()=>pageDialog(),'Settings2']
  ]);
}
function printAreaActions(el){
  popup(el,[
    ['Set print area',()=>editPrintAreas('set'),'SquareDashed'],
    ['Add to print area',()=>editPrintAreas('add'),'Grid2X2Plus'],
    ['Clear print area',()=>editPrintAreas('clear'),'Trash2']
  ]);
}
function moveBreakLine(line,n){
  const {axis,area,areaIndex,edge,id,manual,first,leaf}=line,s=current();
  if(s!==pageLayerState?.sheet)throw Error('The worksheet changed. Try again.');
  if(n===id)return;
  const horizontal=axis==='x',k=horizontal?0:1;
  const outside=n<=area[k]||n>area[k+2];
  if(!edge&&outside&&!manual)throw Error('To change automatic breaks, adjust page setup or drag inside the print area.');
  let message;
  change(()=>{
    const page=s.page??={};
    if(edge){
      const next=[...area];
      next[k+(edge==='end'?2:0)]=edge==='end'?n-1:n;
      safeArea(...next,Number.MAX_SAFE_INTEGER);
      const areas=page.areas?.length?page.areas:[];
      if(areas.some((prior,i)=>i!==areaIndex&&overlap(prior,next)))throw Error('Print areas cannot overlap.');
      areas[areaIndex]=next;
      page.areas=areas;
      // Page geometry should be valid before replacing a usable layout.
      printPlan('sheet',printPreferences(s));
      message='Print area · '+selectionAddress(next);
    }else{
      if(manual)breakOnAxis(s,axis,id,false);
      if(!outside){
        breakOnAxis(s,axis,n,true);
        const prefs=printPreferences(s);
        if(n>first){
          const repeat=!horizontal&&prefs.repeat&&!page.rows&&!page.columns;
          const span=leaf.axes[axis].span(first,n,repeat);
          if(span==null)throw Error('Choose a visible boundary outside merged cells and repeated titles.');
          const space=horizontal?leaf.paper.insideW:leaf.paper.insideH;
          const fit=space/(span+(horizontal?leaf.labelW:leaf.labelH));
          if(fit+1e-7<leaf.scale)useBreakScale(s,fit);
        }
        message='Page break before '+breakLabel(axis,n);
      }else message='Page break removed';
    }
    validatePage(s);
  },true);
  notice(message);focusGrid();
}
function editBreakLine(line){
  const {axis,edge,id,manual}=line,colAxis=axis==='x';
  const label=edge?(edge==='start'?'First ':'Last ')+(colAxis?'column':'row'):'Break before '+(colAxis?'column':'row');
  const index=edge==='end'?id-1:id;
  const input=textInput(label,colAxis?col(index):index+1);
  const ui=panel(edge?'Resize print area':'Move page break','Apply',()=>{
    const [first,last]=pageAxisRange(input.value.trim(),!colAxis);
    if(first!==last)throw Error('Enter one '+(colAxis?'column letter.':'row number.'));
    moveBreakLine(line,first+(edge==='end'?1:0));
  });
  ui.content.append(labelled(label,[input]),element('small','','You can also drag the boundary on the worksheet.'));
  if(!edge&&manual)ui.footer.prepend(action('Remove break',()=>{moveBreakLine(line,0);ui.dialog.close()},'outline','Minus'));
  ui.open(input);
}
