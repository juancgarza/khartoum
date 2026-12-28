"use strict";
// A sheet is a sparse array of rows. Avoid spreading holes or creating a million
// placeholders when writing a cell near the bottom edge.
const EMPTY_STYLE=Object.freeze({});
const blockLimit=250000;
function safeArea(l,t,r,d,limit=blockLimit){
  if(![l,t,r,d].every(Number.isInteger)||l<0||t<0||r>=maxCols||d>=maxRows||r<l||d<t)throw Error('Range outside A1:XFD1048576');
  if((d-t+1)*(r-l+1)>limit)throw Error('Select at most '+limit.toLocaleString('en-US')+' cells for this operation.');
}
function put(s,x,y,v){
  if(s.runs&&s.rows[y]?.[x]!==v)delete s.runs[ref(x,y)];
  if(s.pictures&&s.rows[y]?.[x]!=null&&s.rows[y][x]!==v)delete s.pictures[ref(x,y)];
  if(s.readings&&s.rows[y]?.[x]!=null&&s.rows[y][x]!==v)delete s.readings[ref(x,y)];
  if(v===''){
    const row=s.rows[y];
    if(!row)return;
    delete row[x];
    if(x===row.length-1){
      const keys=Object.keys(row);
      row.length=keys.length?Number(keys.at(-1))+1:0;
      if(!row.length){
        delete s.rows[y];
        if(y===s.rows.length-1){
          const keys=Object.keys(s.rows);
          s.rows.length=keys.length?Number(keys.at(-1))+1:0;
        }
      }
    }
  }else{
    (s.rows[y]??=[])[x]=v;
  }
}
function* entries(s){
  for(const ky of Object.keys(s.rows)){
    const row=s.rows[ky];if(!row)continue;
    for(const kx of Object.keys(row)){
      const v=row[kx];if(v!=null&&v!=='')yield [+kx,+ky,String(v)];
    }
  }
}
let extents=new WeakMap(),cachedRows=new WeakMap();
function clearBounds(s){extents.delete(s);cachedRows.delete(s)}
function getExtent(s){
  if(extents.has(s))return extents.get(s);
  const size={x:0,y:0,spills:[],arrayCandidates:[],multiline:[]};
  const rows=Object.keys(s.rows),i=book.sheets.indexOf(s);
  size.y=Number(rows.at(-1)||0);
  for(const g of s.sparklines||[])for(const {address} of g.series){
    const [x,y]=position(address);size.x=Math.max(size.x,x);size.y=Math.max(size.y,y);
  }
  for(const {range:[,,x,y]} of s.tables||[]){size.x=Math.max(size.x,x);size.y=Math.max(size.y,y)}
  for(const row of rows){
    const y=Number(row),cells=s.rows[y];
    if(!cells)continue;
    size.x=Math.max(size.x,cells.length-1);
    for(const x of Object.keys(cells)){
      // Only formula cells can anchor a dynamic result.
      const text=cells[x];if(text?.includes("\n"))size.multiline.push([Number(x),y]);
      if(!/^[=+@]/.test(text??''))continue;
      if(!s.arrayTargets?.[ref(Number(x),y)]&&!/[A-Za-z_][\w.]*\s*\(|[:{#\[]|\.[\p{L}_]|^[=+]\s*[A-Za-z_]+$/u.test(text))continue;
      size.arrayCandidates.push([Number(x),y]);
      const array=model.getCellArrayStructure(i,y+1,Number(x)+1);
      const shape=array.DynamicAnchor||array.ArrayAnchor;
      if(!shape)continue;
      const right=Number(x)+shape[0]-1,last=y+shape[1]-1;
      size.x=Math.max(size.x,right);size.y=Math.max(size.y,last);
      size.spills.push([Number(x),y,right,last]);
    }
  }
  extents.set(s,size);return size;
}
function usedBounds(s=current()){return getExtent(s)}
function dataRows(s=current()){
  if(cachedRows.has(s))return cachedRows.get(s);
  const result=new Set(Object.keys(s.rows).map(Number));
  for(const [,t,,d] of getExtent(s).spills)for(let j=t;j<=d;j++)result.add(j);
  const sorted=Array.from(result).sort((a,b)=>a-b);
  cachedRows.set(s,sorted);return sorted;
}
function valueAt(x,y){
  const hit=values[y]?.[x];
  if(hit!==undefined)return hit;
  if(x<0||y<0||x>=maxCols||y>=maxRows)return '';
  const value=model.getFormattedCellValue(book.index,y+1,x+1);
  if(value!=='' || raw(x,y)!=='')(values[y]??=[])[x]=value;
  return value;
}
function* calculated(s=current()){
  const idx=book.sheets.indexOf(s);
  for(const y of dataRows(s)){
    const columns=model.getColumnsWithData(idx,y+1);
    for(const c of columns){
      const x=c-1;
      yield [x,y,idx===book.index?valueAt(x,y):model.getFormattedCellValue(idx,y+1,c)];
    }
  }
}
function numberAt(x,y,v=valueAt(x,y),index=book.index){
  if(model.getCellType(index,y+1,x+1)!==1)return null;
  return Number(model.getCell(index,y+1,x+1).text);
}
function resetValues(full=true,delta=null){
  if(full){rememberCalculation();traceIndex=null;clearArrows()}
  resetSparks();values=[];
  if(full)validationMarkers=new WeakMap();
  if(full){
    const src=current(),size=extents.get(src);
    extents=new WeakMap();cachedRows=new WeakMap();
    // A scalar edit inside the existing data rectangle cannot change its
    // extent unless a formula may start or stop spilling.
    if(delta&&size&&!size.multiline.length&&!size.arrayCandidates.length&&delta.every(([x,y,prior,next])=>x<=size.x&&y<=size.y&&next!==''&&!next.includes('\n')&&!/^[=+@]/.test(next)&&!/^[=+@]/.test(prior)))extents.set(src,size);
  }
  // Small sheets expose all their results immediately. Big sheets read only
  // visible values, plus those explicitly requested by charts, finds or export.
  const s=current(),extent=usedBounds(s);
  if((extent.x+1)*(extent.y+1)<=1500){
    for(let y=0;y<=extent.y;y++){
      values[y]=[];
      for(const c of model.getColumnsWithData(book.index,y+1))valueAt(c-1,y);
    }
  }
}
function calculateWorkbook(now=null,replay=null){
  model=freshModel(pendingEdits?.length?{prev:model,delta:pendingEdits}:null,now,replay);
  resetValues();
}
function applyInputDelta(index,delta,reverse){
  if(!delta.length)return;
  for(const [x,y,prior,next] of delta){
    const v=reverse?prior:next;
    installAdapters(model,v);
    model.setUserInput(index,y+1,x+1,inputText(v));
  }
  model.evaluateEdits(index,delta);
}
let pendingEdits=null,tableWrites=null;
function set(x,y,v){
  if(x<0||y<0||x>=maxCols||y>=maxRows)throw Error('Outside the worksheet');
  const merge=mergeAt(x,y);if(merge&&(merge[0]!==x||merge[1]!==y)&&v!=='')throw Error('Cannot edit part of a merged cell.');
  const next=String(v).replace(/\r\n?/g,'\n');
  clearOrValidate(x,y,next);
  const s=current(),prior=raw(x,y);
  if(prior===next)return;
  requireWritable(s,x,y);
  if(s.arrayTargets){
    const key=ref(x,y),target=s.arrayTargets[key];
    if(target?.[0])throw arrayIssue(targetAt(x,y));
    const child=model.getCellArrayStructure(book.index,y+1,x+1).ArrayChild;
    if(child&&s.arrayTargets[ref(child[1]-1,child[0]-1)]?.[0])throw arrayIssue(arrayAround(x,y));
    if(target)delete s.arrayTargets[key];
  }
  if(s.whatIf?.length&&whatIfAt(x,y))throw Error('Edit the data table from Data → What-if analysis or convert it to cells first.');
  if((s.pivot||s.pivotViews?.length)&&pivotAt(x,y))throw Error('Edit the PivotTable from Data or convert it to cells first.');
  if(pendingEdits){
    const type=model.getCellArrayStructure(book.index,y+1,x+1);
    if(type.DynamicChild||type.ArrayChild)throw Error('Edit the first cell of this array formula.');
    pendingEdits.push([x,y,prior,next]);
  }
  if(tableWrites?.sheet===s)tableWrites.delta.push([x,y,prior,next]);
  put(s,x,y,next);
}
function remember(entry){
  if(liveLink?.updating){
    if(liveLink.snapshot&&liveLink.snapshot===undo.at(-1))return;
    liveLink.snapshot=entry;
  }
  undo.push(entry);redo.length=0;
  if(undo.length>80)undo.shift();
  // Large structural snapshots are intentionally bounded independently of cell edits.
  let snapshots=0;
  for(let i=undo.length-1;i>=0;i--){
    if(undo[i].snapshot&&++snapshots>10){undo.splice(0,i+1);break}
  }
}
function writeCells(fn){
  if(pendingEdits)return fn();
  const index=book.index,s=current(),delta=[];
  // Header renames, growth and calculated columns can change multiple
  // worksheets. Retain them as one structural undo record.
  if(s.chartSheet||s.arrayTargets||s.tables?.length||s.pictures&&Object.keys(s.pictures).length||s.readings&&Object.keys(s.readings).length||s.runs&&Object.keys(s.runs).length){
    pendingEdits=delta;
    try{change(fn);recordEdits(delta)}finally{pendingEdits=null}
    return;
  }
  const checks=validationWrites;
  pendingEdits=delta;
  validationWrites=new Map();
  try{
    fn();
    if(!delta.length)return;
    applyInputDelta(index,delta,false);
    validateWrites(validationWrites);
    const priorValues = values;
    resetValues(true,delta);
    repaintEdits(priorValues);finder?.schedule();navigationPane?.schedule();
    remember({index,delta,at:{...a},areas:activeAreas(),block:activeBlock()});
    recordEdits(delta);
    updateUndo();save();
  }catch(e){
    for(let j=delta.length-1;j>=0;j--){
      const [x,y,old]=delta[j];put(s,x,y,old);
    }
    if(delta.length)compute();
    render();throw e;
  }finally{pendingEdits=null;validationWrites=checks}
}
function updateUndo(){
  $('undo').disabled=!undo.length;$('redo').disabled=!redo.length;
  for(const el of document.querySelectorAll('#chartStage .page-history'))el.disabled=$(el.title.toLowerCase()).disabled;
}
// Structural undo records must restore the displayed manual results, too.
// The flag is consumed by freshModel on rollback, undo or redo.
function historySnapshot(snapshot){
  if(model?.pendingCalculation?.size)snapshot.pendingResults=pendingResults();
  return snapshot;
}
function change(fn,visualOnly=false,authorized=null,verify=null,now=null,replay=null){
  const guard=protectionSnapshot();
  const old=historySnapshot(cloneWithSnapshots(book)),before={...a},areas=activeAreas(),block=activeBlock(),previous=tableWrites;
  const source=current(),checks=validationWrites;
  validationWrites=new Map();
  tableWrites=!visualOnly&&source?.tables?.length?{sheet:source,delta:[]}:null;
  try{
    fn();
    if(tableWrites?.delta.length&&current()===source)tableInputChanges(source,tableWrites.delta);
    if(book.slicerCaches)pruneSlicers();
    checkChartPages(book.sheets);
    checkProtection(old,guard,authorized);
    // A reviewed scenario and its commit use the same clock for volatile formulas.
    if(!visualOnly||model.readsFormats)calculateWorkbook(now,replay);
    validateWrites(validationWrites);
    if(verify)verify();
    render();
    finder?.schedule();remember({snapshot:old,at:before,areas,block});updateUndo();
    save();
  }catch(e){
    book=old;a=before;b={...a};bindAreas(areas);bindBlock(block);
    const failed=pendingEdits;
    try{pendingEdits=null;compute();render()}finally{pendingEdits=failed}
    throw e;
  }finally{tableWrites=previous;validationWrites=checks}
}
function historyStep(from,to){
  const entry=from.at(-1);if(!entry)return;
  const inverse=entry.snapshot?{snapshot:historySnapshot(book),at:{...a},areas:activeAreas(),block:activeBlock()}:entry;
  if(entry.snapshot){
    book=entry.snapshot;compute();
  }else{
    const {index,delta}=entry;
    const back=from===undo;
    const patches=back?[...delta].reverse():delta;
    book.index=index;
    for(const [x,y,old,next] of patches)put(current(),x,y,back?old:next);
    applyInputDelta(index,patches,back);
    resetValues();
  }
  from.pop();to.push(inverse);
  a={...entry.at};b={...a};bindAreas(entry.areas);bindBlock(entry.block);render();finder?.schedule();revealCell(a.x,a.y);save();
}
function serializeBook(source=book){
  const {_id,importWarnings,importKind,...fields}=source;
  if(fields.media)fields.media=livePictureAssets(source);
  if(source===book&&model?.pendingCalculation?.size)fields.pendingResults=pendingResults();
  return JSON.stringify({...fields,version:2,sheets:source.sheets.map(s=>{
    const rows=Object.keys(s.rows);let footprint=0;
    for(const y of rows)footprint+=s.rows[y]?.length||0;
    if(s.rows.length<rows.length*3+50&&footprint<500000&&rows.every(y=>s.rows[y].length<500))return s;
    const {rows:_,...meta}=s;
    return {...meta,cells:[...entries(s)]};
  })});
}
function decodeBook(input){
  if(!input||!Array.isArray(input.sheets)||input.sheets.length>maxSheets)throw Error('Invalid workbook file.');
  delete input._id;
  if(input.version&&input.version>2)throw Error('This workbook requires a newer Khartoum version.');
  for(const s of input.sheets){
    if(!s||typeof s!=="object")throw Error("Invalid worksheet.");
    if(s.cells){
      if(!Array.isArray(s.cells))throw Error('Invalid sparse data');
      s.rows=[];
      for(const item of s.cells){
        if(!Array.isArray(item)||item.length!==3)throw Error('Invalid cell data');
        const [x,y,v]=item;
        if(!Number.isInteger(x)||!Number.isInteger(y)||x<0||y<0||x>=maxCols||y>=maxRows||typeof v!=='string')throw Error('Invalid cell coordinate or value');
        put(s,x,y,v);
      }
      delete s.cells;
    }else if(Array.isArray(s.rows)){
      for(let y=0;y<s.rows.length;y++)if(s.rows[y]===null)delete s.rows[y];
    }
  }
  return input;
}
function delimited(separator,source){
  const s=current(),bounds=usedBounds(s);
  safeArea(0,0,bounds.x,bounds.y,5000000);
  const lines=[];
  for(let y=0;y<=bounds.y;y++){
    const fields=[];
    const end=source?s.rows[y]?.length||0:bounds.x+1;
    for(let x=0;x<end;x++){
      const v=source?raw(x,y):valueAt(x,y);
      fields.push((v.includes(separator)||/["\n\r]/.test(v))?'"'+v.replaceAll('"','""')+'"':v);
    }
    lines.push(fields.join(separator));
  }
  return lines.join(separator===','?'\r\n':'\n')+'\n';
}
