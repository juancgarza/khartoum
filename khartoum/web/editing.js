"use strict";
// Keyboard, clipboard and formula entry work in worksheet coordinates, even when
// a source or destination is outside the mounted window.
const cmdKey=e=>e.ctrlKey||e.metaKey;
function attempt(fn){
  try{return fn()}catch(e){notice(e?.message||String(e))}
}
function selectionAddress([l,t,r,d]=rect()){
  return ref(l,t)+(l===r&&t===d?'':':'+ref(r,d));
}
function inRect(x,y,[l,t,r,d]){return x>=l&&y>=t&&x<=r&&y<=d}
function overlap(u,v){return u[0]<=v[2]&&v[0]<=u[2]&&u[1]<=v[3]&&v[1]<=u[3]}
function selectRect([l,t,r,d],scroll=false){
  a={x:l,y:t};b={x:r,y:d};if(scroll)revealCell(l,t);highlight();
}
function visibleArea(fn,range){
  if(!range&&forAreas(fn,true))return;
  const [l,t,r,d]=range||rect();
  safeArea(l,t,r,d);
  const filtered=editingFiltered();
  for(let y=t;y<=d;y++){
    if(filtered&&gridState.y.hidden(y))continue;
    for(let x=l;x<=r;x++)fn(x,y);
  }
}
function clearSelected(){
  editSheets(()=>{
    const spillSet=usedBounds().spills;
    removeArrayTagsForClear();
    if(activeBand()){
      const filtered=editingFiltered();
      for(const [x,y] of entries(current()))if(selectedCell(x,y)&&(!filtered||!gridState.y.hidden(y)))set(x,y,'');
      return;
    }
    visibleArea((x,y)=>{
      if(!raw(x,y)&&spillSet.some(p=>inRect(x,y,p)&&selectedCell(p[0],p[1])))return;
      set(x,y,'');
    });
  });
}
function jumpEdge(dx,dy){
  const axis=dx?gridState.x:gridState.y,start=dx?b.x:b.y,sign=dx||dy;
  const coords=Array.from(dx?model.getColumnsWithData(book.index,b.y+1):model.getRowsWithData(book.index,b.x+1),
    i=>i-1).filter(i=>!axis.hidden(i)&&(dx?valueAt(i,b.y):valueAt(b.x,i))!=='').sort((a,b)=>a-b);
  let i=lowerBound(coords,start),target;
  if(coords[i]===start){
    target=start;
    while(coords[i+sign]!==undefined&&coords[i+sign]===axis.next(target,sign)){
      i+=sign;target=coords[i];
    }
    if(target===start)target=coords[i+sign];
  }else target=coords[sign>0?i:i-1];
  if(target===undefined){
    target=axis.filtered?axis.filtered.at(sign>0?-1:0):sign>0?(dx?maxCols:maxRows)-1:0;
    if(axis.hidden(target))target=axis.next(target,-sign);
  }
  return dx?[target,b.y]:[b.x,target];
}
// The Text mask affects future keyboard input, never an existing value.
// The leading quote is the engine's literal marker. Keep it out of the
// formula bar and translate references only for actual formulas.
function typedEntry(v,x,y){
  if(typeAsText(x,y))return !v||v.startsWith("'")?v:"'"+v;
  return canonicalFormula(numberEntry(v),x,y);
}
function typingText(){
  return !formulaHome&&typeAsText(a.x,a.y);
}
function fillSelection(v,typed=false){
  if(activeBand())safeArea(...selectionLimits());
  const base=typed?canonicalFormula(numberEntry(v),a.x,a.y):v;
  editSheets(()=>visibleArea((x,y)=>{
    const value=typed&&typeAsText(x,y)?typedEntry(v,x,y):translated(base,x-a.x,y-a.y);
    set(x,y,value);
  }));
}
function duplicateStyle(x,y,st){
  preserveCellLock(x,y,st?structuredClone(st):{});
}
function fillRange(src,dest,series=true,control=false){
  safeArea(...dest);
  const [l,t,r,d]=src,w=r-l+1,h=d-t+1;
  changeSheets(()=>{
    if(current().merges?.some(m=>overlap(m,dest)))throw Error('Unmerge the cells before filling.');
    const predict=series&&dragPatterns(src,dest,control);
    const sparks=[],copies=[],rules=clipboardRules(current(),src);
    visibleArea((x,y)=>{
      if(inRect(x,y,src))return;
      fillCheckCell(x,y);
      const fromX=l+((x-l)%w+w)%w,fromY=t+((y-t)%h+h)%h,addr=ref(fromX,fromY);
      const trend=predict&&predict(x,y);
      const source=concealedCell(current(),fromX,fromY)?copyLiteral(fromX,fromY):raw(fromX,fromY);
      set(x,y,trend?trend.value:translated(source,x-fromX,y-fromY));
      if(!trend){
        setReading(x,y,current().readings?.[addr]);
        setTextRuns(x,y,current().runs?.[addr]);
        setCellPicture(x,y,current().pictures?.[addr]);
      }
      const style=seriesStyle(fromX,fromY,trend?.date);
      duplicateStyle(x,y,style);
      const spark=sparkAt(fromX,fromY);
      if(spark)sparks.push({spark,x,y});
      if(rules&&!sheetProtected(current())){
        const c={x:fromX,y:fromY,style};
        rules(c);copies.push({c,x,y});
      }
    },dest);
    if(copies.length){
      const fresh=copies.filter(({c,x,y})=>c.validation&&!validationAt(x,y));
      if(fresh.length)pasteRules(fresh,'validation');
      if(copies.some(({c})=>c.conditions))pasteRules(copies,'conditions');
    }
    transferSparks(sparks,current());
  });
}
function fillDirection(dir){
  requireRectangle();
  const [l,t,r,d]=rect();
  const sources={down:[l,t,r,t],up:[l,d,r,d],right:[l,t,l,d],left:[r,t,r,d]};
  if((dir==='down'||dir==='up')?d===t:r===l)throw Error('Select the source and destination together.');
  fillRange(sources[dir],rect(),false);
}
function fillToNeighbor(){
  requireRectangle();
  const [l,t,r,d]=rect();
  const adjacent=[l-1,r+1].find(x=>x>=0&&x<maxCols&&valueAt(x,d+1));
  if(adjacent===undefined)return;
  let end=d;
  while(end+1<maxRows&&valueAt(adjacent,end+1)&&end-d<blockLimit)end++;
  const range=[l,t,r,end];
  fillRange(rect(),range);selectRect(range);
}
function copyLiteral(x,y){
  const v=valueAt(x,y);
  if(v==='')return '';
  const type=model.getCellType(book.index,y+1,x+1);
  if(type===2)return excelLiteral(v);
  if(type===1){
    const n=numberAt(x,y,v);
    if(n!==null)return String(n);
  }
  return v;
}
function clipboardText(row){
  return row.map(v=>/[\r\n\t"]/.test(v)?'"'+v.replaceAll('"','""')+'"':v).join('\t');
}
function captureRange(cut=false,detached=false){
  if(cut&&groupedSheets().length)throw Error('Use Copy to paste into a group or ungroup the sheets before cutting.');
  const mask=activeAreas();
  if(mask&&cut)throw Error('Cut one rectangular range at a time.');
  if(mask&&mask.lines.length*mask.columns.length!==mask.ids.length)
    throw Error('Copy cells that line up in matching rows or columns.');
  const bounds=mask?.bounds||rect(),[l,t,r,d]=bounds;
  if(!mask)safeArea(...bounds);
  if(cut&&current().whatIf?.some(p=>overlap(whatIfBody(p),bounds)))throw Error('Convert the data table to values before cutting it.');
  if(cut&&activeFilters().length)throw Error('Clear filters before moving a range.');
  const cells=[],lines=[],filter=activeFilters().length;
  const rules=clipboardRules(current(),bounds);
  const ys=mask?.lines||seq(d-t+1).map(j=>j+t),xs=mask?.columns||seq(r-l+1).map(i=>i+l);
  for(const y of ys){
    if(filter&&gridState.y.hidden(y))continue;
    const row=[],line=[];
    for(const x of xs){
      const text=valueAt(x,y);
      const type=model.getCellArrayStructure(book.index,y+1,x+1);
      const fixed=type.ArrayChild||type.ArrayAnchor;
      const fixedArea=fixed?arrayAround(x,y):null;
      const partial=fixed&&!!(mask||filter||fixedArea[0]<l||fixedArea[1]<t||fixedArea[2]>r||fixedArea[3]>d);
      if(cut&&partial)throw arrayIssue(fixedArea);
      if(cut&&type.DynamicChild)throw Error('Copy dynamic results as values.');
      if(cut)requireWritable(current(),x,y);
      const literal=copyLiteral(x,y),cell=model.getCell(book.index,y+1,x+1);
      const child=type.DynamicChild||type.ArrayChild;
      const detached=child&&(!inRect(child[1]-1,child[0]-1,bounds)||mask&&!mask.cells.has(selectionKey(child[1]-1,child[0]-1))||filter&&gridState.y.hidden(child[0]-1));
      // TABLE requires a separate extent record. Copy its displayed cells as
      // constants so a paste never leaves a bare, invalid TABLE formula.
      const s=current(),addr=ref(x,y),pic=s.pictures?.[addr],spark=sparkAt(x,y);
      const hide=partial||detached||concealedCell(s,x,y)||s.whatIf?.length&&whatIfAt(x,y);
      const c={x,y,spark,display:text,type:cell?.type||0,picture:pic,resultPicture:storedPicture(x,y)?.key,literal,
        arrayTarget:hide?null:s.arrayTargets?.[addr],
        v:hide?literal:raw(x,y),blank:!cell&&!raw(x,y)&&!pic&&!spark,
        number:cell?.type===1?Number(cell.text):null,style:structuredClone(styleAt(x,y)),
        note:s.notes?.[addr],noteDetails:s.noteDetails?.[addr],thread:s.threads?.[addr],link:s.links?.[addr],
        reading:s.readings?.[addr],runs:s.runs?.[addr]};
      if(rules)rules(c);
      row.push(c);
      line.push(text);
    }
    cells.push(row);lines.push(clipboardText(line));
  }
  if(!cells.length)throw Error('Choose visible cells.');
  const widths=xs.map(x=>gridState.x.size(x));
  let merges=0;
  if(!cut&&!mask&&!filter)for(const [x,y,end,last] of current().merges||[]){
    if(x<l||y<t||end>r||last>d)continue;
    cells[y-t][x-l].span=[end-x+1,last-y+1];merges++;
    for(let j=y;j<=last;j++)for(let i=x;i<=end;i++)if(j!==y||i!==x)cells[j-t][i-l].covered=true;
  }
  const captured={cells,widths,bounds,mask,merges,epoch:book.date1904===true,sheet:book.index,source:current(),cut,token:newDocumentId(),text:lines.join('\n')};
  if(detached)return captured;
  clipboard=captured;
  paintSelection();return clipboard;
}
function copyToSystem(cut){
  const clip=captureRange(cut);
  writeSystemRange(clip);
  focusGrid();
}
function pasteCut(clip,x,y){
  const [l,t,r,d]=clip.bounds;
  if(sheetPivots(clip.source).some(v=>overlap(v.range,clip.bounds)))throw Error('Convert the PivotTable to cells before cutting it.');
  if(clip.source!==book.sheets[clip.sheet]||clip.cells.some(row=>row.some(c=>(clip.source.rows[c.y]?.[c.x]??'')!==c.v)))throw Error('Source has changed. Cut the range again.');
  if(activeFilters().length)throw Error('Clear filters before moving a range.');
  if(current().merges?.some(m=>overlap(m,[x,y,x+r-l,y+d-t]))||clip.source.merges?.some(m=>overlap(m,clip.bounds)))throw Error('Unmerge the cells before moving them.');
  for(const row of clip.cells)for(const c of row){
    put(clip.source,c.x,c.y,'');
    delete clip.source.styles[ref(c.x,c.y)];
    for(const key of ['notes','noteDetails','threads','arrayTargets'])if(clip.source[key])delete clip.source[key][ref(c.x,c.y)];
    if(clip.source.links)delete clip.source.links[ref(c.x,c.y)];
  }
  for(const row of clip.cells)for(const c of row){
    const xx=x+c.x-l,yy=y+c.y-t;
    set(xx,yy,c.v);
    if(c.arrayTarget)(current().arrayTargets??={})[ref(xx,yy)]=c.arrayTarget.slice();
    duplicateStyle(xx,yy,c.style);
    setAnnotations(xx,yy,c);setLink(xx,yy,c.link);setReading(xx,yy,c.reading);setTextRuns(xx,yy,c.runs);setCellPicture(xx,yy,c.picture);
  }
  moveReferences(clip.sheet,clip.bounds,book.index,x,y);
  moveTrialInputs(clip.source,clip.bounds,x,y);
  const sparks=[];
  for(const row of clip.cells)for(const c of row)if(c.spark)sparks.push({spark:c.spark,x:x+c.x-l,y:y+c.y-t});
  transferSparks(sparks,clip.source,true);
}
function pasteExternal(text){
  if(!text)return;
  const [l,t]=rect(),data=csvRows(text,'\t');
  if(activeAreas()){
    if(data.length!==1||data[0].length!==1)throw Error('Paste several cells into a single rectangular destination.');
    return editSheets(()=>visibleArea((x,y)=>set(x,y,typedEntry(data[0][0],x,y))));
  }
  const w=data.reduce((n,row)=>Math.max(n,row.length),0);
  if(!w)return;
  safeArea(l,t,l+w-1,t+data.length-1);
  let end=t;
  editSheets(()=>{
    end=t;
    data.forEach((row,j)=>{
      if(j){
        const n=editingFiltered()?gridState.y.next(end,1):end+1;
        if(n===end)throw Error('Clear the filter to paste more rows.');
        end=n;
      }
      row.forEach((v,i)=>set(l+i,end,typedEntry(v,l+i,end)));
    });
  });
  selectRect([l,t,l+w-1,end]);
}
function handleClipboard(e){
  if(e.target!==grid)return;
  e.preventDefault();
  attempt(()=>{
    if(e.type==='paste'){
      const only=pasteValuesOnly;pasteValuesOnly=false;
      const data=e.clipboardData,text=data.getData('text/plain'),html=data.getData('text/html');
      const internal=clipboard?.token&&(data.getData('application/x-khartoum')===clipboard.token||
        html.includes('data-khartoum-copy="'+clipboard.token+'"')&&text.replace(/\r\n?/g,'\n')===clipboard.text);
      if(internal||only&&!html&&text&&clipboard?.text===text)return pasteCells(only?'values':'all');
      const table=readClipboardTable(html,text);
      if(table){
        pasteCells(only?'values':'all',table);
        clipboard=table;paintSelection();
        if(table.count)notice('Pasted results. Review '+table.count+(table.count===1?' formula':' formulas')+' in Paste Special.');
      }else if(data.files?.[0]?.type?.startsWith('image/'))pastePicture(data.files[0]);
      else pasteExternal(text);
      return;
    }
    const clip=captureRange(e.type==='cut');
    e.clipboardData.setData('application/x-khartoum',clip.token);
    e.clipboardData.setData('text/plain',clip.text);
    const html=clipboardTable(clip);
    if(html)e.clipboardData.setData('text/html',html);
  });
}
let pasteValuesOnly=false;
function setNote(x,y,value){
  editNoteDetails(x,y,value);
}
function nextPosition(x,y,dx,dy){
  const m=mergeAt(x,y);
  if(m){if(dx>0)x=m[2];if(dy>0)y=m[3]}
  x=gridState.x.next(x,dx);y=gridState.y.next(y,dy);
  const target=mergeAt(x,y);
  return target?[target[0],target[1]]:[x,y];
}
function keyInGrid(e){
  if(e.target!==grid||!menu.hidden||e.isComposing)return;
  const key=e.key,lower=key.toLowerCase(),cmd=cmdKey(e),shift=e.shiftKey;
  const arrows={ArrowLeft:[-1,0],ArrowRight:[1,0],ArrowUp:[0,-1],ArrowDown:[0,1]};
  const act=(fn)=>{e.preventDefault();attempt(fn)};
  if(cmd&&!e.altKey){
    if(key==='+'||key==='='&&shift)return act(()=>shiftCellDialog(false));
    if(key==='-'&&!shift)return act(()=>shiftCellDialog(true));
  }
  if(cmd&&!e.altKey&&!shift){
    if(e.ctrlKey&&!e.metaKey&&lower==='q')return act(quickAnalysis);
    if(key==='1')return act(formatCellsDialog);
    const toggleKey={'2':'bold','3':'italic','4':'underline','5':'strike'}[key];
    if(toggleKey)return act(()=>$(toggleKey).click());
  }
  if(cmd&&!e.altKey&&shift){
    const patterns={'!':'#,##0.00','@':'h:mm AM/PM','#':'d-mmm-yy','$':'"$"#,##0.00;[Red]("$"#,##0.00)','%':'0%','^':'0.00E+00'};
    const symbol=/^[1-7]$/.test(key)?' !@#$%^&'[+key]:key==='-'?'_':key==='`'?'~':key;
    if(Object.hasOwn(patterns,symbol))return act(()=>applyNumberFormat('custom',patterns[symbol]));
    if(symbol==='~')return act(()=>applyNumberFormat('general'));
    if(symbol==='&'||symbol==='_')return act(()=>setBorders(symbol==='&'?'outer':'none'));
    if(symbol===':'||symbol===';')return act(()=>fillSelection(new Date().toISOString().slice(11,19),true));
  }
  if(formatBrush&&key==='Enter')return act(paintFormats);
  if(formatBrush&&key==='Escape')return act(stopPainter);
  if(cmd&&lower==='v'&&e.altKey)return act(pasteDialog);
  if(cmd&&lower==='v'){pasteValuesOnly=shift;return}
  const shortcuts={
    z:()=>$(shift?'redo':'undo').click(),y:()=>$('redo').click(),
    t:()=>tablePanel(),b:()=>$('bold').click(),i:()=>$('italic').click(),u:()=>$('underline').click(),
    '`':toggleFormulaDisplay,k:editLink,d:()=>fillDirection('down'),r:()=>fillDirection('right'),
    a:selectSheetOrRegion,g:shift?statisticsPanel:goToDialog,e:flashDialog,
    h:()=>findCells(true),'/':showShortcuts,
    ';':()=>fillSelection(new Date().toISOString().slice(0,10),true),
    ' ':()=>shift?selectBand('both',0):selectAxisShortcut('x'),'.':advanceCorner,
  };
  if(!cmd&&!shift&&key==='F1'&&e.altKey)return act(()=>quickChart(false));
  if(!cmd&&!e.altKey&&key==='F11')return act(shift?()=>$('add').click():quickChart);
  if(key==='F3'&&!cmd&&shift&&!e.altKey)return act(()=>guidedFunction());
  if(key==='F3'&&!e.altKey)return act(cmd?(shift?createSelectionNames:manageNames):()=>pasteNameDialog());
  if(key==='F5'&&e.altKey&&!shift)return act(cmd?refreshAllData:refreshSelectedData);
  if(key==='F5'&&!cmd&&!e.altKey)return act(goToDialog);
  if(e.altKey&&!cmd&&!shift&&(key==='='||e.code==='Equal'))return act(()=>autoSum());
  if(e.altKey&&key===';')return act(()=>selectSpecial('visible'));
  if(cmd&&shift&&(key==='*'||key==='8'))return act(()=>selectSpecial('region'));
  if(cmd&&!shift&&key==='[')return act(()=>selectSpecial('precedents'));
  if(cmd&&!shift&&key===']')return act(()=>selectSpecial('dependents'));
  if(cmd&&key==='8')return act(toggleOutlineSymbols);
  if(e.altKey&&shift&&['ArrowRight','ArrowLeft'].includes(key))return act(()=>outlinePanel(key==='ArrowLeft'));
  if(cmd&&shift&&key==='F5')return act(()=>openRecord(a.x,a.y));
  if(cmd&&Object.hasOwn(shortcuts,lower))return act(shortcuts[lower]);
  if(key===' '&&!shift&&!cmd&&(cellCheckState(a.x,a.y)||validationAt(a.x,a.y)?.kind==='checkbox'))return act(toggleChecks);
  if(key===' '&&shift)return act(()=>selectAxisShortcut('y'));
  if(key==='Escape')return act(()=>{clipboard=null;select(a.x,a.y)});
  if(key==='Home'||key==='End')return act(()=>{
    const home=key==='Home',end=cmd&&!home?sheetFootprint(book.index).last:usedBounds();
    let x=home?0:end.x,y=cmd?(home?0:end.y):b.y;
    if(gridState.x.hidden(x))x=gridState.x.next(x,home?1:-1);
    if(gridState.y.hidden(y))y=gridState.y.next(y,home?1:-1);
    select(x,y,shift);
  });
  if(key==='PageDown'||key==='PageUp')return act(()=>{
    const dir=key==='PageDown'?1:-1;
    if(cmd){
      if(shift)return adjacentSheetGroup(dir);
      let i=book.index+dir;
      while(book.sheets[i]?.hidden)i+=dir;
      if(book.sheets[i])switchTo(i);
      return;
    }
    const axis=gridState.y;
    let y=b.y;
    for(let i=0;i<Math.max(1,Math.floor((axis.viewport-axis.leading)/axis.normal)-1);i++)y=axis.next(y,dir);
    select(b.x,y,shift);
  });
  if(Object.hasOwn(arrows,key))return act(()=>{
    const step=arrows[key];
    if(shift&&!cmd&&extendBand(...step))return;
    select(...(cmd?jumpEdge(...step):nextPosition(b.x,b.y,...step)),shift);
  });
  if(key==='Enter'||key==='Tab')return act(()=>{
    if(cmd)return fillSelection(cellSource(a.x,a.y));
    const dir=shift?-1:1;
    if(nextInSelection(key==='Enter',dir))return;
    if(key==='Tab'&&(protectedTab(dir)||navigateTable(dir)))return;
    select(...nextPosition(a.x,a.y,key==='Tab'?dir:0,key==='Enter'?dir:0));
  });
  if(key==='Backspace'||key==='Delete')return act(()=>{if(!deleteChecks())clearSelected()});
  if(key==='F2')return act(cmd&&shift?()=>commentEditor():shift?editNote:()=>startEdit());
  if(key==='F9')return act(shift&&!cmd?calculateActiveSheet:recalculateWorkbook);
  if(cmd||e.altKey)return;
  if(key.length===1)return act(()=>startEdit(key));
}
function dimensions(axis,from,to,value){
  const horizontal=axis==='x',key=horizontal?'widths':'heights';
  if(to-from>50000)throw Error('Select fewer than 50,000 headers at once.');
  if(value!=null&&(!Number.isFinite(value)||value<(horizontal?24:14)||value>(horizontal?1200:600)))throw Error(horizontal?'Choose 24 to 1,200 pixels':'Choose 14 to 600 pixels');
  change(()=>{
    const map=current()[key]??={};
    for(let i=from;i<=to;i++){
      if(value==null)delete map[i];else map[i]=Math.round(value);
    }
  },true);
}
function chooseSize(axis){
  const [l,t,r,d]=rect(),h=axis==='x',s=h?l:t;
  ask(h?'Column width':'Row height',String(gridState[axis].size(s)),v=>dimensions(axis,s,h?r:d,+v),'Enter a size in pixels.','Apply');
}
function cellMeasure(v,st){
  measureContext.font=(st.italic?'italic ':'')+(st.bold?'bold ':'')+(st.size||13)+'px '+(st.font||'OpenMono');
  let w=0;
  for(const line of v.split('\n'))w=Math.max(w,measureContext.measureText(line).width);
  return Math.ceil(w)+24+(st.choices?.length?20:0);
}
function fitHeaders(axis,from,to){
  const h=axis==='x',result={};
  if(to-from>5000)throw Error('Select a smaller number of headers to fit.');
  for(let i=from;i<=to;i++)result[i]=h?48:26;
  for(const [x,y,v] of calculated()){
    const i=h?x:y;
    if(i<from||i>to||!v)continue;
    const st=styleAt(x,y),text=renderedValue(v,numberAt(x,y,v),st);
    const box=alignedDimensions(text,st,gridState.x.size(x));
    result[i]=Math.min(h?900:600,Math.max(result[i],h?box.width:box.height));
  }
  change(()=>Object.assign(current()[h?'widths':'heights']??={},result),true);
}
function autoSize(axis){
  const [l,t,r,d]=rect();fitHeaders(axis,axis==='x'?l:t,axis==='x'?r:d);
}
function toggleHeaders(axis,show){
  const h=axis==='x',key=h?'hiddenCols':'hiddenRows',s=current();
  const [l,t,r,d]=rect(),from=h?l:t,to=h?r:d;
  if(to-from>50000)throw Error('Choose fewer than 50,000 headers to hide.');
  if(!show&&activeFilters().length&&axis==='y')throw Error('Clear filters before hiding rows.');
  change(()=>{
    if(show)delete s[key];
    else{
      const ids=new Set(s[key]||[]);
      for(let i=from;i<=to;i++)ids.add(i);
      s[key]=[...ids].sort((a,b)=>a-b);
      const step=to===(h?maxCols:maxRows)-1?-1:1;
      let n=step>0?to+1:from-1;
      while(ids.has(n))n+=step;
      if(n<0||n>=(h?maxCols:maxRows))throw Error('Keep at least one visible header.');
      a[axis]=n;b={...a};
    }
  },h);
  revealCell(a.x,a.y);
}
function freezePanes(columns,lines){
  if(columns>100||lines>100)throw Error('Freeze at most the first 100 rows or columns.');
  change(()=>{
    const s=current();
    delete s.split;delete s.freeze;s.freezeRows=lines;s.freezeCols=columns;
  },true);
  revealCell(a.x,a.y);
}
function setupHeaders(){
  for(const th of grid.querySelectorAll('th[scope]')){
    const h=th.scope==='col',axis=h?'x':'y',i=h?columnIndex(th):rowIndex(th),metric=gridState[axis];
    if(i>0&&metric.hidden(i-1))th.classList.add('gap-before');
    const grip=document.createElement('i');
    grip.className='resize-'+axis;
    grip.title='Drag to resize · Double-click to fit';
    grip.onpointerdown=e=>{
      if(e.button!==0)return;
      e.preventDefault();e.stopPropagation();
      const start=h?e.clientX:e.clientY,original=metric.size(i),ratio=(h?th.getBoundingClientRect().width:th.getBoundingClientRect().height)/original;
      const guide=document.createElement('div');
      guide.className='resize-guide '+axis;
      view.before(guide);
      const bounds=view.getBoundingClientRect();
      let next=original;
      function move(e){
        const here=h?e.clientX:e.clientY;
        next=Math.max(h?24:14,Math.min(h?1200:600,Math.round(original+(here-start)/ratio)));
        guide.style.cssText=h?'height:'+bounds.height+'px;left:'+here+'px;top:'+bounds.top+'px':'width:'+bounds.width+'px;top:'+here+'px;left:'+bounds.left+'px';
        guide.dataset.size=next+' px';
      }
      const done=e=>{
        window.removeEventListener('pointermove',move);
        window.removeEventListener('pointercancel',done);
        window.removeEventListener('pointerup',done);
        guide.remove();
        if(e.type==='pointerup'&&Math.abs(next-original)>=2)attempt(()=>dimensions(axis,...headingSpan(axis,i),next));
      };
      window.addEventListener('pointermove',move);
      window.addEventListener('pointerup',done);
      window.addEventListener('pointercancel',done);
    };
    grip.ondblclick=e=>{e.stopPropagation();attempt(()=>fitHeaders(axis,...headingSpan(axis,i)))};
    th.append(grip);
  }
}
let dragSource,dragFrame=0,dragPoint,dragBand;
function beginSelection(e,c=e.target.closest('th,td')){
  if(!c||e.button!==0)return;
  if(pickReference(e,c))return;
  if(cmdKey(e)&&c.classList.contains('linked')){
    e.preventDefault();attempt(()=>followLink(linkAt(columnIndex(c),rowIndex(c))));return;
  }
  const x=columnIndex(c),y=rowIndex(c);
  if(dirty||!edit.hidden||formulaHome)commit();
  focusGrid();
  const box=c.getBoundingClientRect();
  const handle=c.classList.contains('handle')&&Math.abs(e.clientX-box.right)<6&&Math.abs(e.clientY-box.bottom)<6;
  if(formatBrush&&x>=0&&y>=0){
    brushDrag=true;filling=false;drag=e.pointerType==='mouse';
    select(x,y,e.shiftKey,false);
    return;
  }
  if(cmdKey(e)&&!handle)return attempt(()=>startAddSelection(x,y,e.pointerType==='mouse'));
  if(x<0||y<0){
    selectHeading(x,y,e.shiftKey);
    if((x>=0||y>=0)&&e.pointerType==='mouse'){
      dragBand=activeBand()?.axis;
      drag=!!dragBand;filling=false;
    }
    return;
  }
  filling=handle;
  dragSource=rect();
  if(!filling)select(x,y,e.shiftKey,false);
  drag=e.pointerType==='mouse';
}
function trackSelection(c){
  const x=columnIndex(c),y=rowIndex(c);
  if(dragBand){
    const next=dragBand==='x'?x:y,band=activeBand();
    if(band&&next>=0&&next!==band.to)selectBand(dragBand,band.from,next);
    return;
  }
  if(selectionBrush)return attempt(()=>extendAddSelection(x,y));
  if(filling){
    const [l,t,r,d]=dragSource;
    const range=[Math.min(l,x),Math.min(t,y),Math.max(r,x),Math.max(d,y)];
    selectRect(range);
  }else if(x!==b.x||y!==b.y)select(x,y,true,false);
}
function dragScroll(){
  dragFrame=0;
  if(!drag&&!picking||!dragPoint)return;
  if(picking?.pane&&picking.pane.isConnected)return;
  const box=view.getBoundingClientRect(),g=gridState;
  const left=box.left+g.x.leading*g.scale,top=box.top+g.y.leading*g.scale;
  const right=box.right-12,bottom=box.bottom-12;
  const {x,y}=dragPoint;
  const axis=dragBand||picking?.axis;
  const dx=axis==='y'?0:x<left?-1:x>right?1:0,dy=axis==='x'?0:y<top?-1:y>bottom?1:0;
  if(!dx&&!dy)return;
  view.scrollBy(dx*22,dy*18);showWindow();
  const td=document.elementFromPoint(Math.min(right-2,Math.max(left+2,x)),Math.min(bottom-2,Math.max(top+2,y)))?.closest('td');
  if(td&&grid.contains(td)){
    if(picking)extendPick(td);else trackSelection(td);
  }
  dragFrame=requestAnimationFrame(dragScroll);
}
function endSelection(cancel,control=false){
  const fill=filling;
  drag=filling=false;dragPoint=null;selectionBrush=dragBand=null;
  cancelAnimationFrame(dragFrame);dragFrame=0;
  if(brushDrag){
    brushDrag=false;
    if(!cancel)attempt(paintFormats);
    return;
  }
  if(!fill||cancel||rect().every((n,i)=>dragSource[i]===n))return;
  attempt(()=>fillRange(dragSource,rect(),true,control));
}
function editNote(){
  const x=a.x,y=a.y;
  if(current().threads?.[ref(x,y)]){reviewWindow(auditId());return}
  ask('Note on '+ref(x,y),current().notes?.[ref(x,y)]||'',v=>change(()=>setNote(x,y,v),true),'Hover over the cell to read its note.');
}
function pasteMenu(el){
  popup(el,[['Paste all',()=>pasteCells()],['Values only',()=>pasteCells('values')],
    ...(!clipboard?.external?[['Formulas and content',()=>pasteCells('formulas')]]:[]),
    ['Formatting only',()=>pasteCells('formats')],['Transpose',()=>pasteCells('transpose')],
    ...(!clipboard?.external?[['Paste link',()=>pasteCells('link')]]:[]),
    ...(clipboard?.count?[['Review clipboard formulas…',()=>clipboardFormulaDialog(clipboard)]]:[]),
    ['More options…',pasteDialog,'SlidersHorizontal']]);
}
function editMenu(el){
  popup(el,[
    ['Undo',()=>$('undo').click(),'Undo2'],['Redo',()=>$('redo').click(),'Redo2'],
    ['Cut',()=>copyToSystem(true),'Scissors'],['Copy',()=>copyToSystem(false),'Copy'],
    ['Paste',()=>pasteCells(),'ClipboardPaste'],['Paste special…',()=>pasteMenu(el),'ClipboardList'],
    ['Fill down',()=>fillDirection('down'),'ArrowDown'],['Fill right',()=>fillDirection('right'),'ArrowRight'],
    ...(groupedSheets().length?[['Fill across worksheets…',fillAcrossDialog,'Copy']]:[]),
    ['Fill up',()=>fillDirection('up'),'ArrowUp'],['Fill left',()=>fillDirection('left'),'ArrowLeft'],
    ['Array formula…',arrayPanel,'Grid2X2'],
    ['Series…',seriesDialog,'ListOrdered'],['Flash Fill…',flashDialog,'Zap'],
    ['Go To…',goToDialog,'Crosshair'],['Go To Special…',specialDialog,'ListChecks'],
    ['Find and replace…',()=>findCells(true),'Replace'],['Clear values',clearSelected,'Trash2'],
    ['Keyboard shortcuts',showShortcuts,'Keyboard']
  ]);
}
function cellContext(e){
  const td=e.target.closest('td,th');if(!td)return;
  e.preventDefault();
  const x=columnIndex(td),y=rowIndex(td);
  const el={getBoundingClientRect:()=>({left:e.clientX,top:e.clientY,bottom:e.clientY})};
  focusGrid();
  const [l,t,r,d]=rect();
  if(x<0||y<0){
    const h=y<0,axis=h?'x':'y',word=h?'column':'row';
    if(x<0&&y<0)return editMenu(el);
    if(activeBand()?.axis!==axis||(h?(x<l||x>r):(y<t||y>d)))selectHeading(x,y,false);
    const range=rect(),n=h?range[2]-range[0]+1:range[3]-range[1]+1,label=n===1?word:n+' '+word+'s';
    return popup(el,[
      ['Insert '+label+(h?' left':' above'),()=>shiftGrid(word,false,n),h?'Columns3':'Rows3'],
      ['Delete '+label,()=>shiftGrid(word,true,n),'Trash2'],
      ['Group '+label,()=>groupSelection(axis),h?'Columns3':'Rows3'],
      ...(outlineGroups(current(),axis).length?[['Ungroup '+label,()=>groupSelection(axis,true)]]:[]),
      ['Hide '+label,()=>toggleHeaders(axis,false),'EyeOff'],
      ['Show all '+word+'s',()=>toggleHeaders(axis,true),'Eye'],
      ['Resize '+label+'…',()=>chooseSize(axis),h?'UnfoldHorizontal':'UnfoldVertical'],
      ['Fit to contents',()=>autoSize(axis),h?'FoldHorizontal':'FoldVertical'],
      ['Freeze through '+word,()=>freezePanes(h?range[2]+1:current().freezeCols||0,h?gridState.y.fixed:range[3]+1),h?'PanelLeft':'PanelTop'],
      ...(h?[['Filter by this column…',()=>filterPanel(x),'ListFilter']]:[]),
      ['Clear values',clearSelected,'Trash2']
    ]);
  }
  if(!selectedCell(x,y))select(x,y);
  const has=current().notes?.[ref(a.x,a.y)];
  popup(el,[['Cut',()=>copyToSystem(true),'Scissors'],['Copy',()=>copyToSystem(false),'Copy'],
    ['Paste',()=>pasteCells(),'ClipboardPaste'],['Paste special…',()=>pasteMenu(el),'ClipboardList'],
    ...($('quickAnalysis').hidden?[]:[['Quick Analysis…',quickAnalysis,'Zap']]),
    ['Insert cells…',()=>shiftCellDialog(false),'Grid2X2'],['Delete cells…',()=>shiftCellDialog(true),'Trash2'],
    ['Insert row above',()=>shiftGrid('row',false),'Rows3'],['Insert column left',()=>shiftGrid('column',false),'Columns3'],
    ...(linkAllowed(linkAt(a.x,a.y))?[['Open link',()=>followLink(linkAt(a.x,a.y)),'Link']]:[]),
    [current().threads?.[ref(a.x,a.y)]?'Show comments':'New comment…',()=>current().threads?.[ref(a.x,a.y)]?reviewWindow(auditId()):commentEditor(),'Plus'],
    ...(targetAt()?[['Array formula…',arrayPanel,'Grid2X2']]:[]),
    ...pivotDetailItems(x,y),...tableMenuItems(),
    ...(auditSource(auditId())?[['Explain formula…',()=>openExplanation(),'BookOpenText']]:[]),
    ['Inspect cell…',inspectFormula,'SearchCode'],['Edit link…',editLink,'Link'],[has?'Edit note…':'Add note…',editNote,'StickyNote'],...(has?[['Remove note',()=>change(()=>setNote(a.x,a.y,''),true),'Trash2']]:[]),
    ['Format cells…',()=>formatCellsDialog(),'Grid2X2'],['Clear values',clearSelected,'Trash2'],['Clear formatting',clearFormatting,'PaintBucket']]);
}
function clearFormatting(){eraseSelectionStyles()}
function installEditing(){
  grid.onpointerdown=beginSelection;
  grid.onpointerover=e=>{const td=e.target.closest(dragBand?'th,td':'td');if(drag&&td)trackSelection(td)};
  grid.ondblclick=e=>{
    if(formatBrush)return;
    const td=e.target.closest('td');if(!td)return;
    const box=td.getBoundingClientRect();
    if(td.classList.contains('handle')&&Math.abs(e.clientX-box.right)<6&&Math.abs(e.clientY-box.bottom)<6)attempt(fillToNeighbor);
    else if(pivotIntersection(pivotAt(),a.x,a.y))attempt(()=>showPivotDetails());
    else if(pivotLabelHit(pivotAt(),a.x,a.y))attempt(()=>togglePivotItem(pivotLabelHit(pivotAt(),a.x,a.y)));
    else startEdit();
  };
  grid.oncontextmenu=cellContext;
  window.addEventListener('pointerup',e=>endSelection(false,cmdKey(e)));
  window.addEventListener('pointercancel',()=>endSelection(true));
  window.addEventListener('pointermove',e=>{
    if(drag||picking){
      dragPoint={x:e.clientX,y:e.clientY};
      if(!dragFrame)dragFrame=requestAnimationFrame(dragScroll);
    }
  });
  view.onfocus=focusGrid;
  grid.onkeydown=keyInGrid;
  // Charts and floating pictures are siblings of the grid. A drawing
  // operation leaves focus here, so grid shortcuts won't receive undo.
  $('charts').onkeydown=e=>{
    if(e.defaultPrevented||e.isComposing||e.altKey||!cmdKey(e)||!menu.hidden||
       !/^[zy]$/i.test(e.key)||e.target.closest('textarea,input,select,[contenteditable]'))return;
    e.preventDefault();e.stopPropagation();
    $(e.shiftKey||e.key.toLowerCase()==='y'?'redo':'undo').click();
    focusGrid();
  };
  grid.oncut=grid.oncopy=grid.onpaste=handleClipboard;
  window.addEventListener('keyup',e=>{if(e.key.toLowerCase()==='v')pasteValuesOnly=false});
}
// A formula can be composed across tabs. Keep the original selection alive
// until the user commits or cancels, and never save the temporary sheet.
let formulaHome=null,transferring=false;
function visitForFormula(e,index){
  const input=document.activeElement;
  if(![bar,edit].includes(input)||!input.value.startsWith('=')||typingText())return;
  e.preventDefault();e.stopPropagation();
  if(book.index===index)return;
  if(!formulaHome)formulaHome={index:book.index,a:{...a},b:{...b},areas:activeAreas(),block:activeBlock(),sx:view.scrollLeft,sy:view.scrollTop};
  const start=input.selectionStart,end=input.selectionEnd,v=input.value,changed=dirty;
  if(e.shiftKey){
    const anchor=formulaHome.first??book.index;
    formulaHome.first=anchor;
    formulaHome.span=[Math.min(anchor,index),Math.max(anchor,index)];
  }else{
    formulaHome.first=index;
    delete formulaHome.span;
  }
  transferring=true;
  bar.focus({preventScroll:true});edit.hidden=true;
  book.index=index;
  a={x:0,y:0};b={...a};view.scrollTo(0,0);
  rows=400;cols=32;resetValues(false);render();
  bar.value=edit.value=v;bar.setSelectionRange(start,end);dirty=changed;
  transferring=false;
  showReferences(bar);
}
function returnFromFormula(){
  if(!formulaHome)return;
  const {index,a:anchor,b:other,sx,sy,areas,block}=formulaHome;
  const v=bar.value,changed=dirty;
  formulaHome=null;book.index=index;
  a=anchor;b=other;bindAreas(areas);bindBlock(block);resetValues(false);render();
  view.scrollTo(sx,sy);showWindow();
  bar.value=v;dirty=changed;
}
const referenceColors=['#256bcc','#a048ab','#c36815','#097b63','#d04d62'];
function showReferences(input){
  for(const td of $('paneFrame').querySelectorAll('.reference')){
    td.classList.remove('reference');td.style.removeProperty('--ref');
  }
  if(!input||!input.value.startsWith('=')||typingText())return;
  const {index,a:anchor}=formulaHome||{index:book.index,a};
  const refs=directReferences(canonicalFormula(input.value,anchor.x,anchor.y),index,anchor.x,anchor.y);
  for(const [idx,{i,range}] of refs.slice(0,64).entries()){
    if(i!==book.index||!range)continue;
    const color=referenceColors[idx%referenceColors.length];
    for(const g of splitState?splitState.all.map(node=>node.g):[gridState])for(const y of g.lines){
      if(y<range[1]||y>range[3])continue;
      for(const x of g.columns){
        if(x<range[0]||x>range[2])continue;
        const td=cell(x,y,g);
        td?.classList.add('reference');td?.style.setProperty('--ref',color);
      }
    }
  }
}
function showArgument(input){
  const help=$('argument');
  help.hidden=true;
  showReferences(input);
  if(!input.value.startsWith('=')||!tips.hidden||typingText())return;
  const arg=argumentAt(input.value,input.selectionStart);
  if(!arg)return;
  const [name,number]=arg;
  help.replaceChildren();
  const title=document.createElement('b');title.textContent=name+'(';
  help.append(title);
  const hint=hintFor(standardFunctionName(name));if(hint){
    const parts=hint.split(formulaSeparator()+' ');
    parts.forEach((part,i)=>{
      if(i)help.append(formulaSeparator()+' ');
      const el=document.createElement(i===Math.min(number,parts.length)-1?'b':'span');
      el.textContent=part;help.append(el);
    });
  }else help.append('argument '+number);
  help.append(')');
  const box=input.getBoundingClientRect();help.hidden=false;
  help.style.top=(box.bottom+help.offsetHeight+5<innerHeight?box.bottom+3:Math.max(4,box.top-help.offsetHeight-3))+'px';
  help.style.left=Math.max(4,Math.min(box.left,innerWidth-help.offsetWidth-5))+'px';
}
function updateEditor(input){
  if(input===edit&&!edit.hidden){
    const box=cellBox(a.x,a.y);
    edit.style.width=Math.max(box.offsetWidth,Math.min(gridState.w-gridState.x.screen(a.x)-10,cellMeasure(input.value,styleAt(a.x,a.y))+15))+'px';
    edit.style.height=box.offsetHeight+'px';
    edit.style.height=Math.max(box.offsetHeight,Math.min(240,edit.scrollHeight+3))+'px';
  }
  showArgument(input);
}
function commit(cancel=false,fill=false,fixed=false){
  transferring=true;edit.hidden=true;transferring=false;
  returnFromFormula();
  $('argument').hidden=true;tips.hidden=true;showReferences(null);
  if((dirty||fixed)&&!cancel){
    const val=typedEntry(bar.value,a.x,a.y);
    dirty=false;
    try{
      if(fixed&&inputText(val).startsWith('='))enterFixedArray(val);
      else if(fill)fillSelection(bar.value,true);else editSheets(()=>commitCellText(a.x,a.y,typedEntry(bar.value,a.x,a.y)));
    }catch(e){bar.value=displayedSource(a.x,a.y);notice(e.message||String(e));return false}
  }else{
    bar.value=displayedSource(a.x,a.y);dirty=false;
  }
  return true;
}
function installInputs(){
  for(const input of [bar,edit]){
    input.oninput=()=>{
      dirty=true;
      if(input===edit)bar.value=edit.value;else edit.value=bar.value;
      updateEditor(input);
    };
    input.onkeyup=e=>{if(document.activeElement===input&&['ArrowLeft','ArrowRight','Home','End'].includes(e.key))updateEditor(input)};
    input.onclick=()=>updateEditor(input);
    input.onkeydown=e=>{
      if(functionInputKeys(input,e))return;
      if(e.key==='F3'&&!cmdKey(e)&&!e.altKey&&!e.isComposing){
        e.preventDefault();attempt(()=>pasteNameDialog(input));return;
      }
      if(formatEditorSelection(e,input))return;
      if(e.isComposing||!['Enter','Escape','Tab'].includes(e.key))return;
      e.preventDefault();
      if(e.altKey&&e.key==='Enter'){
        input.setRangeText('\n',input.selectionStart,input.selectionEnd,'end');
        input.dispatchEvent(new Event('input'));return;
      }
      const fill=e.key==='Enter'&&cmdKey(e);
      const ok=commit(e.key==='Escape',fill,fill&&e.shiftKey);
      focusGrid();
      if(ok&&!fill&&e.key!=='Escape'){
        const dir=e.shiftKey?-1:1;
        if(nextInSelection(e.key==='Enter',dir))return;
        if(e.key==='Tab'&&attempt(()=>protectedTab(dir)||navigateTable(dir)))return;
        select(...nextPosition(a.x,a.y,e.key==='Tab'?dir:0,e.key==='Enter'?dir:0));
      }
    };
    input.onblur=()=>{
      if(transferring)return;
      if(dirty||!edit.hidden||formulaHome)commit();
      else{$('argument').hidden=true;showReferences(null)}
    };
  }
}
function mergeAt(x,y){return current().merges?.find(m=>inRect(x,y,m))}
function showShortcuts(){
  const dlg=document.createElement('dialog');
  dlg.id='keys';dlg.setAttribute('aria-label','Keyboard shortcuts');
  const title=document.createElement('h2');title.append('Keyboard shortcuts');
  const close=button('Close','X',()=>dlg.close());title.append(close);dlg.append(title);
  for(const [key,label] of [
    ['F6 / Shift + F6','Move between worksheet controls'],
    ['Ctrl + arrows','Jump to the edge of data'],['Shift + arrows','Extend a selection'],
    ['Ctrl + Home / End','First or last used cell'],['Ctrl + Page ↑ / ↓','Change worksheet'],
    ['Ctrl + Shift + Page ↑ / ↓','Extend or shrink a worksheet group'],['Ctrl / Shift + click tab','Toggle sheet or select a range of tabs'],
    ['Ctrl + Shift + G','Workbook statistics'],['Ctrl + End','Last cell including formatting'],
    ['Ctrl + A','Select data, then the whole sheet'],['Ctrl + G / F5','Go To or Go To Special'],
    ['Ctrl / Shift + Space','Select a column or row'],['Ctrl + Shift + Space','Select the whole sheet'],
    ['Tab / Enter','Move across or down a selection'],['Ctrl + .','Next corner of the selection'],
    ['Ctrl + plus / minus','Insert or delete cells, rows, or columns'],
    ['Ctrl + click or drag','Select separate areas'],['Alt + ;','Select visible cells'],['Ctrl + Shift + *','Select current region'],
    ['Ctrl + [ / ]','Select direct precedents or dependents'],['Ctrl + F / H','Find or replace'],
    ['Ctrl + `','Show formulas'],['Ctrl + K','Edit a link'],['Ctrl + D / R','Fill down or right'],['Ctrl + E','Flash Fill'],['Ctrl + Enter','Fill selection with an entry'],
    ['Shift + F3','Insert a function or edit its arguments'],
    ['Ctrl + A after a function name','Open Function Arguments'],['Ctrl + Shift + A','Insert argument names after a function name'],
    ['F3 / Ctrl + F3','Paste a name or open Name Manager'],['Ctrl + Shift + F3','Create names from labels'],
    ['Ctrl + Shift + F5','View fields in the selected cell'],
    ['Alt + F5','Refresh the selected query or PivotTable'],['Ctrl + Alt + F5','Refresh all query results and PivotTables'],
    ['Esc during refresh','Cancel pending queries'],
    ['Alt + =','AutoSum'],['Ctrl + Q','Quick Analysis'],['Ctrl + T','Create or edit a table'],['Tab in the last table cell','Add a row'],
    ['Ctrl + Shift + V','Paste values'],['Ctrl + Alt + V','Paste Special'],['F2 / Shift + F2','Edit cell or note'],['Ctrl + Shift + F2','Add a comment or reply'],
    ['Ctrl + 1','Format cells'],['Ctrl + 5','Strikethrough'],
    ['F4','Cycle reference anchors'],['F9','Recalculate workbook'],['Shift + F9','Calculate active sheet'],['Alt + Enter','Line break in cell'],
    ['Ctrl + B / I / U','Bold, italic, underline'],['Ctrl + S','Download backup'],
    ['Ctrl + P','Print or save as PDF'],
    ['Ctrl + Z / Y','Undo or redo'],['Ctrl + /','Show shortcuts'],['F1','Command palette'],['Ctrl + Shift + P','Command palette'],['Alt + 1 / 2 / 3 / 4','Sheet, SQL, Buckets or Redis']
  ]){
    const row=document.createElement('div'),k=document.createElement('kbd');
    k.textContent=key;row.append(label,k);dlg.append(row);
  }
  dlg.onclose=()=>{dlg.remove();focusGrid()};document.body.append(dlg);dlg.showModal();
}
