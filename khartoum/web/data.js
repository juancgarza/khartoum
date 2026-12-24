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
  for(const row of rows){
    const y=Number(row),cells=s.rows[y];
    if(!cells)continue;
    size.x=Math.max(size.x,cells.length-1);
    for(const x of Object.keys(cells)){
      // Only formula cells can anchor a dynamic result.
      const text=cells[x];if(text?.includes("\n"))size.multiline.push([Number(x),y]);
      if(!/^[=+@]/.test(text??''))continue;
      if(!/[A-Za-z_][\w.]*\s*\(|[:{#]|^[=+]\s*[A-Za-z_]+$/.test(text))continue;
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
function selectionStats(){
  const [l,t,r,d]=rect();
  if(l===r&&t===d)return '';
  let count=0,n=0,sum=0;
  function add(x,y,v){
    if(!v || gridState.y?.hidden(y) || gridState.x?.hidden(x))return;
    count++;
    const numericValue=numberAt(x,y,v);
    if(numericValue!==null){sum+=numericValue;n++}
  }
  if((r-l+1)*(d-t+1)<=8192){
    for(let y=t;y<=d;y++)for(let x=l;x<=r;x++)add(x,y,valueAt(x,y));
  }else{
    for(const y of dataRows()){
      if(y<t||y>d)continue;
      for(const c of model.getColumnsWithData(book.index,y+1)){
        if(c>l&&c<=r+1)add(c-1,y,valueAt(c-1,y));
      }
    }
  }
  if(!count)return '';
  const fmt=n=>n.toLocaleString('en-US',{maximumFractionDigits:6});
  return n?'Average: '+fmt(sum/n)+'   Count: '+count+'   Sum: '+fmt(sum):'Count: '+count;
}
function numberAt(x,y,v=valueAt(x,y),index=book.index){
  if(v===''||model.getCellType(index,y+1,x+1)!==1)return null;
  if(numeric(v))return +v;
  // IronCalc returns formatted display strings for currency/date literals.
  if(!(book.sheets[index].rows[y]?.[x]??"").startsWith('=')){
    const content=model.getCellContent(index,y+1,x+1);
    if(numeric(content))return +content;
  }
  const date=/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(v);
  if(date)return Date.UTC(+date[3],+date[1]-1,+date[2])/86400000+25569;
  const iso=/^(\d{4})-(\d{2})-(\d{2})$/.exec(v);
  if(iso)return Date.UTC(+iso[1],+iso[2]-1,+iso[3])/86400000+25569;
  const time=/^(\d+):(\d{2})(?::(\d{2}))?$/.exec(v);
  if(time)return (+time[1]*3600 + +time[2]*60 + +(time[3]||0))/86400;
  const amount=v.replace(/[$,%\s()]/g,'');
  return numeric(amount)?Number(amount)*(v.includes('%')?.01:1)*(v.startsWith('(')?-1:1):null;
}
function resetValues(full=true,delta=null){
  values=[];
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
function calculateWorkbook(){
  const next=freshModel();
  model?.free();model=next;
  resetValues();
}
function applyInputDelta(index,delta,reverse){
  if(!delta.length)return;
  model.pauseEvaluation();
  try{
    for(const [x,y,prior,next] of delta){
      const v=reverse?prior:next;
      if(v==='')model.rangeClearContents(index,y+1,x+1,y+1,x+1);
      else{installAdapters(model,v);model.setUserInput(index,y+1,x+1,inputText(v))}
    }
  }finally{model.resumeEvaluation()}
  model.evaluate();
  // Drop IronCalc's network-diff queue. History belongs to the workbook UI.
  model.flushSendQueue();
}
let pendingEdits=null;
function set(x,y,v){
  if(x<0||y<0||x>=maxCols||y>=maxRows)throw Error('Outside the worksheet');
  const merge=mergeAt(x,y);if(merge&&(merge[0]!==x||merge[1]!==y)&&v!=='')throw Error('Cannot edit part of a merged cell.');
  const next=String(v).replace(/\r\n?/g,'\n');
  clearOrValidate(x,y,next);
  const s=current(),prior=raw(x,y);
  if(prior===next)return;
  if(pendingEdits){
    const type=model.getCellArrayStructure(book.index,y+1,x+1);
    if(type.DynamicChild||type.ArrayChild)throw Error('Edit the first cell of this array formula.');
    pendingEdits.push([x,y,prior,next]);
  }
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
  pendingEdits=delta;
  try{
    fn();
    if(!delta.length)return;
    applyInputDelta(index,delta,false);
    const priorValues = values;
    resetValues(true,delta);
    repaintEdits(priorValues);
    remember({index,delta,at:{...a}});
    recordEdits(delta);
    updateUndo();save();
  }catch(e){
    for(let j=delta.length-1;j>=0;j--){
      const [x,y,old]=delta[j];put(s,x,y,old);
    }
    if(delta.length)compute();
    render();throw e;
  }finally{pendingEdits=null}
}
function updateUndo(){
  $('undo').disabled=!undo.length;$('redo').disabled=!redo.length;
}
function change(fn,visualOnly=false){
  const old=structuredClone(book),before={...a};
  try{
    fn();
    if(!visualOnly)compute();
    render();
    remember({snapshot:old,at:before});updateUndo();
    save();
  }catch(e){
    book=old;a=before;b={...a};compute();render();throw e;
  }
}
function historyStep(from,to){
  const entry=from.at(-1);if(!entry)return;
  const inverse=entry.snapshot?{snapshot:book,at:{...a}}:entry;
  if(entry.snapshot){
    book=entry.snapshot;compute();
  }else{
    const {index,delta}=entry;
    const back=from===undo;
    const patches=back?[...delta].reverse():delta;
    book.index=index;
    for(const [x,y,old,next] of patches)put(current(),x,y,back?old:next);
    model.setSelectedSheet(index);applyInputDelta(index,patches,back);
    resetValues();
  }
  from.pop();to.push(inverse);
  a={...entry.at};b={...a};render();revealCell(a.x,a.y);save();
}
function serializeBook(source=book){
  const {_id,importWarnings,...fields}=source;
  return JSON.stringify({...fields,version:2,sheets:source.sheets.map(s=>{
    const rows=Object.keys(s.rows);let footprint=0;
    for(const y of rows)footprint+=s.rows[y]?.length||0;
    if(s.rows.length<rows.length*3+50&&footprint<500000&&rows.every(y=>s.rows[y].length<500))return s;
    const {rows:_,...meta}=s;
    return {...meta,cells:[...entries(s)]};
  })});
}
function decodeBook(input){
  if(!input||!Array.isArray(input.sheets)||input.sheets.length>128)throw Error('Invalid workbook file.');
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
