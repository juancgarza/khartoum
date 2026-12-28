"use strict";
function usedCellRange(){
  let {x,y}=usedBounds();
  for(const key of ['styles','notes','threads','pictures','links'])for(const name of Object.keys(current()[key]||{})){
    const [c,r]=position(name);x=Math.max(x,c);y=Math.max(y,r);
  }
  for(const area of current().merges||[]){x=Math.max(x,area[2]);y=Math.max(y,area[3])}
  return [0,0,x,y];
}
function regionAround(x=a.x,y=a.y,index=book.index){
  const table=tableAt(x,y,book.sheets[index]);
  if(table)return table.range.slice();
  const sheet=model.results[index];
  // These sorted lists include spill children. Empty formula results still
  // occupy their own cells and should not split the region in two.
  const occupied=(axis,pos,lo,hi)=>{
    const lanes=sheet[axis].get(pos+1);
    return !!lanes&&lanes[lowerBound(lanes,lo+1)]<=hi+1;
  };
  let l=x,t=y,r=x,d=y,changed;
  do{
    changed=false;
    if(t>0&&occupied('rows',t-1,l,r)){t--;changed=true}
    if(d+1<maxRows&&occupied('rows',d+1,l,r)){d++;changed=true}
    if(l>0&&occupied('columns',l-1,t,d)){l--;changed=true}
    if(r+1<maxCols&&occupied('columns',r+1,t,d)){r++;changed=true}
  }while(changed);
  return [l,t,r,d];
}
function arrayAround(x=a.x,y=a.y){
  const cell=(x,y)=>model.getCellArrayStructure(book.index,y+1,x+1);
  let anchor=cell(x,y);
  const child=anchor.DynamicChild||anchor.ArrayChild;
  if(child){
    [x,y]=[child[1]-1,child[0]-1];
    anchor=cell(x,y);
  }
  const shape=anchor.DynamicAnchor||anchor.ArrayAnchor;
  if(!shape)throw Error('Choose an array formula or one of its results.');
  return [x,y,x+shape[0]-1,y+shape[1]-1];
}
function differentCell(x,y,fromX,fromY){
  if(x===fromX&&y===fromY)return false;
  if(concealedCell(current(),x,y)||concealedCell(current(),fromX,fromY))return false;
  const v=inputText(raw(x,y)),source=inputText(raw(fromX,fromY));
  if(v.startsWith('=')||source.startsWith('='))return translated(source,x-fromX,y-fromY)!==v;
  const get=(x,y)=>model.getCell(book.index,y+1,x+1);
  const src=get(fromX,fromY),dest=get(x,y);
  return src?.type!==dest?.type||src?.text!==dest?.text;
}
function relatedSelection(mode,indirect,include){
  const {edges,cut,deepest}=traceLevels(auditId(),mode,indirect?32:1);
  if(cut||indirect&&deepest===32)throw Error('Too many references to select. Open Trace to explore one level at a time.');
  let outside=false,work=0;
  for(const {owner,first,last} of edges){
    const from=auditPoint(mode==='precedents'?first:owner),to=mode==='precedents'?auditPoint(last):from;
    if(from.i!==book.index){outside=true;continue}
    work+=(to.x-from.x+1)*(to.y-from.y+1);
    if(work>blockLimit*4)throw Error('Too many references to select at once.');
    areaRange([from.x,from.y,to.x,to.y],include);
  }
  return outside;
}
function validationSignature(rule){
  if(!rule)return '';
  const {range,...rest}=rule;
  return JSON.stringify(Object.fromEntries(Object.keys(rest).sort().map(key=>[key,rest[key]])));
}
function specialCells(mode,options={}){
  const s=current(),cells=new Set(),mask=activeAreas(),selected=rect();
  const single=!mask&&selected[0]===selected[2]&&selected[1]===selected[3];
  const whole=options.sheet??single;
  const fits=(x,y)=>whole||selectedCell(x,y);
  const add=(x,y)=>{
    if(!selectableCell(s,x,y))return;
    cells.add(selectionKey(x,y));
    if(cells.size>blockLimit)throw Error('Narrow the selection to 250,000 cells or fewer.');
  };
  let outside=false;
  if(mode==='last'){
    const [,,x,y]=usedCellRange();add(x,y);
  }else if(mode==='array'||mode==='region'){
    const range=mode==='array'?arrayAround():regionAround();
    if(!sheetProtected(s))return {range};
    areaRange(range,add);
  }else if(mode==='precedents'||mode==='dependents'){
    outside=relatedSelection(mode,!!options.indirect,add);
  }else if(mode==='constants'||mode==='formulas'){
    const allowed=new Set(options.types||[1,2,4,16]);
    if(!allowed.size)throw Error('Choose one or more result types.');
    for(const [id,source] of model.inputs[book.index]){
      if(!source||source.startsWith('=')!==(mode==='formulas'))continue;
      const [x,y]=selectionPoint(id);
      if(!fits(x,y)||concealedCell(s,x,y))continue;
      if(allowed.has(model.getCellType(book.index,y+1,x+1)))add(x,y);
    }
  }else if(mode==='notes'||mode==='comments'||mode==='pictures'||mode==='links'){
    const map=mode==='comments'?s.threads:s[mode];
    for(const addr of Object.keys(map||{})){
      const [x,y]=position(addr);if(fits(x,y))add(x,y);
    }
  }else if(mode==='validation'||mode==='conditions'){
    const validation=mode==='validation';
    const same=options.same;
    const signature=v=>validation?validationSignature(v):JSON.stringify(v.rule);
    const list=validation?s.validations||[]:s.rules||[];
    const matching=new Set(same?list.filter(rule=>validation?inRect(a.x,a.y,rule.range):conditionalContains(rule,a.x,a.y)).map(signature):[]);
    if(same&&!matching.size)throw Error('The active cell has no matching rule.');
    const bounds=whole?[0,0,maxCols-1,maxRows-1]:mask?.bounds||selected;
    let work=0;
    for(const rule of list){
      if(same&&!matching.has(signature(rule)))continue;
      for(const [l,t,r,d] of validation?[rule.range]:conditionalAreas(rule)){
        const range=[Math.max(bounds[0],l),Math.max(bounds[1],t),Math.min(bounds[2],r),Math.min(bounds[3],d)];
        if(range[0]>range[2]||range[1]>range[3])continue;
        work+=(range[2]-range[0]+1)*(range[3]-range[1]+1);
        if(work>blockLimit*8)throw Error('Narrow the range to check fewer rules.');
        areaRange(range,(x,y)=>{if(fits(x,y))add(x,y)});
      }
    }
  }else{
    const test=(x,y)=>{
      if(mode==='visible'){
        if(!gridState.x.hidden(x)&&!gridState.y.hidden(y))add(x,y);
      }else if(mode==='blanks'){
        if(!raw(x,y)&&!model.getCell(book.index,y+1,x+1)&&!s.pictures?.[ref(x,y)]&&!mergeAt(x,y))add(x,y);
      }else if(mode==='row'||mode==='column'){
        if(differentCell(x,y,mode==='row'?a.x:x,mode==='row'?y:a.y))add(x,y);
      }else if(mode==='unlocked'&&lockSetting(s,x,y,'locked')===false)add(x,y);
    };
    if(whole)areaRange(usedCellRange(),test);
    else if(!forAreas(test))areaRange(selected,test);
  }
  if(!cells.size)throw Error(outside?'The matching cells are on other worksheets. Open Trace to follow them.':'No cells matched.');
  return {cells,outside};
}
function selectSpecial(mode,options){
  const {cells,range,outside}=specialCells(mode,options);
  if(range)selectRect(range,true);
  else{
    selectAreas(cells);
    if(outside)notice('Selected this sheet’s matches. Use Trace to visit related cells on other sheets.');
  }
  focusGrid();
}
