"use strict";
// SheetML column and row formats are whole styles, not property patches.
// Keep one style per heading and materialize exceptions only where a more
// specific cell, the opposite axis or a perimeter needs a different result.
function updateSelectionStyles(apply,{runs,boundary=false}={}){
  const s=current(),band=activeBand();
  const save=(x,y,style)=>{
    const addr=ref(x,y),inherited=s.rowStyles?.[y]||s.columnStyles?.[x];
    delete style.implicitStyle;
    if(Object.keys(style).length)s.styles[addr]=style;
    else if(inherited)s.styles[addr]={format:'general'};
    else delete s.styles[addr];
    if(runs&&s.runs?.[addr])runs(x,y);
  };
  if(!band){
    visibleArea((x,y)=>{
      const style=editCellStyle(s,x,y);
      apply(style,x,y,false);
      save(x,y,style);
    });
    return;
  }
  requireUnprotected(s);
  const {axis,limits:[l,t,r,d]}=band;
  const all=axis==='both',columns=axis!=='y';
  const key=columns?'columnStyles':'rowStyles',other=columns?'rowStyles':'columnStyles';
  const lo=columns?l:t,hi=columns?r:d;
  const across=Object.keys(s[other]||{}).map(Number);
  if(hi-lo+1>50000||!all&&(hi-lo+1)*(across.length+(boundary?2:0))>blockLimit)
    throw Error('Too many intersecting row and column formats. Select a smaller area.');
  if(all&&boundary)throw Error('Choose specific rows or columns for a perimeter border.');
  const exceptions=new Map();
  function cell(x,y){
    const id=selectionKey(x,y);
    if(exceptions.has(id))return;
    const style=structuredClone(sheetCellStyle(s,x,y));
    apply(style,x,y,false);
    exceptions.set(id,style);
  }
  for(const key of ['styles','runs'])for(const name of Object.keys(s[key]||{})){
    const [x,y]=position(name);
    if(selectedCell(x,y))cell(x,y);
  }
  if(!all){
    if(boundary)across.push(0,columns?maxRows-1:maxCols-1);
    for(let index=lo;index<=hi;index++){
      for(const cross of across)columns?cell(index,cross):cell(cross,index);
    }
  }
  const update=(kind,i)=>{
    const style=structuredClone(s[kind]?.[i]||defaultCellFormat(s));
    apply(style,kind==='columnStyles'?i:1,kind==='rowStyles'?i:1,true);
    if(Object.keys(style).length)(s[kind]??={})[i]=style;
    else if(s[kind])delete s[kind][i];
  };
  for(let index=lo;index<=hi;index++)update(key,index);
  if(all)for(const index of across)update(other,index);
  for(const k of [key,other])if(s[k]&&!Object.keys(s[k]).length)delete s[k];
  for(const [id,style] of exceptions){
    const [x,y]=selectionPoint(id);
    // Keep existing explicit styles independent of later row/column changes.
    const inherited=s.rowStyles?.[y]||s.columnStyles?.[x]||{};
    if(!s.styles[ref(x,y)]&&JSON.stringify(inherited)===JSON.stringify(style)){
      if(runs&&s.runs?.[ref(x,y)])runs(x,y);
      continue;
    }
    save(x,y,style);
  }
}
function eraseSelectionStyles(){
  const s=current();
  requireAction(s,'formatCells');
  changeSheets(()=>updateSelectionStyles(style=>{
    for(const key of Object.keys(style)){
      if(!sheetProtected(current())||!['locked','hideFormula'].includes(key))delete style[key];
    }
  },{runs:(x,y)=>setTextRuns(x,y)}),true);
}
