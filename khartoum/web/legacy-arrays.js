"use strict";
// Keep formula text intact. Imported single-value expressions use Excel's
// implicit intersection. A positive shape is an old fixed (CSE) array.
// Newly entered formulas have no marker and spill freely.
function recordExcelArray(s,x,y,text,formula,cell,warnings,names){
  const kind=attr(formula,'t');
  if(kind==='dataTable'||!text.startsWith('=')||+attr(cell,'cm')>0)return;
  if(kind==='array'&&attr(formula,'ref')){
    const [l,t,r,d]=rangeOf(attr(formula,'ref'));
    if(l!==x||t!==y)return;
    if((r-l+1)*(d-t+1)>blockLimit){warnings.add('oversized array formula ranges');return}
    (s.arrayTargets??={})[ref(x,y)]=[r-l+1,d-t+1];
  }else if(implicitCandidate(text,names)){
    (s.arrayTargets??={})[ref(x,y)]=[0,0];
  }
}
// A name can stand for a whole column without a colon anywhere in the
// cell formula. Ignore LET bindings, string literals and function calls.
// A qualified local name is still a reference in its calling sheet.
function usesExcelName(text,names){
  if(!names?.size)return false;
  for(const {name,call,local} of formulaWords(text.replace(/!(?=[\p{L}_])/gu,'! '))){
    if(!call&&!local&&names.has(name))return true;
  }
  return false;
}
function implicitCandidate(text,names){
  if(isA1Address(text.slice(1).trim()))return false;
  const code=text.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'/g,'_');
  if(code.includes('@')&&maskedTables(code).includes('@'))return false;
  return /[:\[\]{}]|\b(?:ROW|COLUMN|ISFORMULA|FORMULATEXT|OFFSET|INDIRECT|INDEX|XLOOKUP|TEXTSPLIT|TRANSPOSE|MMULT|MINVERSE|MUNIT|FREQUENCY|LINEST|LOGEST|TREND|GROWTH)\s*\(|^=\s*[\p{L}_][\p{L}\p{N}_.]*$/iu.test(code)||usesExcelName(text,names);
}
function arrayTargetMap(s){
  const targets=new Map();
  if(!s.arrayTargets)return targets;
  if(typeof s.arrayTargets!=='object'||Array.isArray(s.arrayTargets))throw Error('Invalid array formula metadata.');
  const occupied=new Set();
  for(const [key,shape] of Object.entries(s.arrayTargets)){
    if(!/^[A-Z]{1,3}[1-9]\d{0,6}$/.test(key)||!Array.isArray(shape)||shape.length!==2||
      !shape.every(Number.isSafeInteger))throw Error('Invalid array formula range.');
    const [x,y]=position(key),[w,h]=shape;
    if(!inputText(s.rows[y]?.[x]||'').startsWith('='))continue;
    if(w||h){
      const range=[x,y,x+w-1,y+h-1];
      safeArea(...range);
      if(occupied.size+w*h>2000000)throw Error('Too many array formula cells.');
      areaRange(range,(xx,yy)=>{
        const k=cellKey(yy+1,xx+1);
        if(occupied.has(k)||((x!==xx||y!==yy)&&s.rows[yy]?.[xx]))
          throw Error('Overlapping fixed array formula at '+ref(xx,yy)+'.');
        occupied.add(k);
      });
    }
    targets.set(cellKey(y+1,x+1),shape);
  }
  return targets;
}
function fixedArrays(s){
  const ranges=[];
  if(s.arrayTargets)for(const [label,[w,h]] of Object.entries(s.arrayTargets)){
    if(!w)continue;
    const [x,y]=position(label);
    ranges.push([x,y,x+w-1,y+h-1]);
  }
  return ranges;
}
function checkArrayShift(s,shiftedRange){
  for(const range of fixedArrays(s)){
    const next=shiftedRange(range);
    if(next&&(next[2]-next[0]!==range[2]-range[0]||next[3]-next[1]!==range[3]-range[1]))
      throw Error('That would split the fixed array '+selectionAddress(range)+'.');
  }
}
function arrayIssue(range){
  return Error('Select the whole array '+selectionAddress(range)+' or use Edit → Array formula.');
}
function removeArrayTagsForClear(){
  const s=current();
  for(const range of fixedArrays(s)){
    if(!activeAreas()&&!overlap(rect(),range))continue;
    let hit=0;
    areaRange(range,(x,y)=>{if(selectedCell(x,y)&&(!editingFiltered()||!gridState.y.hidden(y)))hit++});
    if(!hit)continue;
    if(hit!==(range[2]-range[0]+1)*(range[3]-range[1]+1))throw arrayIssue(range);
    areaRange(range,(x,y)=>requireWritable(s,x,y));
    delete s.arrayTargets[ref(range[0],range[1])];
  }
}
function targetAt(x=a.x,y=a.y){
  const child=model.getCellArrayStructure(book.index,y+1,x+1).ArrayChild;
  if(child){x=child[1]-1;y=child[0]-1}
  const shape=current().arrayTargets?.[ref(x,y)];
  if(shape)return [x,y,x+Math.max(1,shape[0])-1,y+Math.max(1,shape[1])-1];
}
function setArrayFormula(value,range,dynamic=false,replace=false){
  requireRectangle();
  const s=current(),[l,t,r,d]=range;
  safeArea(l,t,r,d);
  const label=ref(l,t),text=inputText(value);
  if(!text.startsWith('=')||text.length===1)throw Error('Enter a formula beginning with =.');
  if(activeFilters().length)throw Error('Clear filters before changing an array formula.');
  if(s.tables?.some(table=>overlap(table.range,range)))throw Error('Choose a range outside Excel tables.');
  const original=targetAt(l,t);
  if(original&&s.arrayTargets[label]?.[0]&&selectionAddress(original)!==selectionAddress(range))throw arrayIssue(original);
  areaRange(range,(x,y)=>{
    requireWritable(s,x,y);
    if(mergeAt(x,y))throw Error('Unmerge the destination first.');
    const structure=model.getCellArrayStructure(book.index,y+1,x+1);
    const child=structure.ArrayChild||structure.DynamicChild;
    if(child&&(child[0]!==t+1||child[1]!==l+1))throw arrayIssue(arrayAround(x,y));
    if(x===l&&y===t)return;
    if(structure.ArrayAnchor||structure.DynamicAnchor)throw arrayIssue(arrayAround(x,y));
    if(raw(x,y)&&!replace)throw Error(ref(x,y)+' contains data. Choose an empty range or allow replacement in Edit → Array formula.');
  });
  change(()=>{
    if(s.arrayTargets)delete s.arrayTargets[label];
    areaRange(range,(x,y)=>{if((x!==l||y!==t)&&raw(x,y))set(x,y,'')});
    set(l,t,text);
    if(!dynamic)(s.arrayTargets??={})[label]=[r-l+1,d-t+1];
  });
  selectRect(dynamic?[l,t,l,t]:range);
  notice(dynamic?'Dynamic array calculation':selectionAddress(range)+' · Fixed array · Ctrl+Shift+Enter');
}
function enterFixedArray(value){
  const prior=targetAt(),range=prior&&current().arrayTargets[ref(prior[0],prior[1])][0]?prior:rect();
  setArrayFormula(value,range);
}
function arrayPanel(){
  requireRectangle();
  const prior=targetAt(),area=prior||rect(),[x,y]=area,label=ref(x,y);
  const existing=current().arrayTargets?.[label];
  if(concealedCell(current(),x,y))throw Error('This formula is hidden on the protected sheet.');
  const formula=textInput('Array formula',displayedSource(x,y)||'=','textarea');
  const fixed=selectInput('Array behavior',[['fixed','Fixed range · Ctrl+Shift+Enter'],['dynamic','Dynamic · Spill freely']]);
  const range=textInput('Output range',selectionAddress(area));
  if(existing)range.readOnly=true;
  const replace=checkBox('Replace values in the output range');
  const ui=panel('Array formula','Apply',()=>{
    const bounds=rangeOf(range.value);
    const value=canonicalFormula(formula.value,bounds[0],bounds[1]);
    setArrayFormula(value,bounds,fixed.value==='dynamic',replace.el.checked);
  });
  formula.style.height='100px';formula.spellcheck=false;
  const update=()=>{
    replace.row.hidden=!!existing||fixed.value==='dynamic';
    if(!existing&&fixed.value==='dynamic')range.value=label;
    else if(!existing&&range.value===label)range.value=selectionAddress(area);
  };
  if(existing&&!existing[0])fixed.value='dynamic';
  fixed.onchange=update;update();
  ui.content.append(element('p','',!existing?'Enter the formula once. A fixed array fills the selected rectangle, even when the result changes size.':
    existing[0]?'This fixed array is edited as one formula. Choose Dynamic to let the result resize.':
    'This imported formula uses implicit intersection to return one value. Choose Dynamic to let it spill or Fixed range to keep the top-left value.'),
    labelled('Array behavior',[fixed]),labelled('Output range · A1',[range]),labelled('Formula',[formula]),replace.row);
  if(existing)ui.content.append(action('Select result range',()=>{ui.dialog.close();selectRect(area,true)}));
  ui.open(formula);
}
