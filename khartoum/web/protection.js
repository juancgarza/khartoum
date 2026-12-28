"use strict";
// SpreadsheetML uses true to prohibit an action. Omitting an attribute is
// different from clearing it. Sheet protection prevents accidental edits.
const sheetRestrictions={
  sheet:false,objects:false,scenarios:false,formatCells:true,formatColumns:true,formatRows:true,
  insertColumns:true,insertRows:true,insertHyperlinks:true,deleteColumns:true,deleteRows:true,
  selectLockedCells:false,sort:true,autoFilter:true,pivotTables:true,selectUnlockedCells:false
};
const sheetProtected=s=>s?.protection?.sheet===true;
const protectedPassword=s=>protectionKeys.some(k=>s.protection?.[k]!=null);
function isRestricted(s,key){
  return sheetProtected(s)&&(s.protection[key]??sheetRestrictions[key]);
}
function validateProtection(s){
  const check=ok=>{if(!ok)throw Error('Invalid worksheet protection settings.')};
  if(s.protection){
    check(typeof s.protection==='object');
    for(const key of Object.keys(sheetRestrictions))if(s.protection[key]!=null)check(typeof s.protection[key]==='boolean');
    for(const k of protectionKeys)if(s.protection[k]!=null)check(typeof s.protection[k]==='string'&&s.protection[k].length<=2048);
  }
  if(s.protectedRanges)check(Array.isArray(s.protectedRanges)&&s.protectedRanges.every(r=>typeof r.sqref==='string'));
  for(const [list,n] of [[s.columnStyles,maxCols],[s.rowStyles,maxRows]]){
    for(const [id,st] of Object.entries(list||{})){
      check(Number.isInteger(+id)&&+id>=0&&+id<n&&st&&typeof st==='object');
      for(const k of ['locked','hideFormula'])if(st[k]!=null)check(typeof st[k]==='boolean');
    }
  }
}
function lockSetting(s,x,y,k){
  return s.styles[ref(x,y)]?.[k]??s.rowStyles?.[y]?.[k]??s.columnStyles?.[x]?.[k]??defaultCellFormat(s)[k];
}
function editableCell(s,x,y){
  return !sheetProtected(s)||lockSetting(s,x,y,'locked')===false;
}
function concealedCell(s,x,y){
  return sheetProtected(s)&&lockSetting(s,x,y,'hideFormula')===true;
}
function selectableCell(s,x,y){
  return !sheetProtected(s)||!isRestricted(s,editableCell(s,x,y)?'selectUnlockedCells':'selectLockedCells');
}
function cellSource(x,y,s=current()){
  return concealedCell(s,x,y)?'':s.rows[y]?.[x]??'';
}
function requireWritable(s,x,y){
  if(!editableCell(s,x,y))throw Error(ref(x,y)+' is locked on the protected sheet “'+s.name+'”.');
}
function requireAction(s,key){
  if(isRestricted(s,key))throw Error('This action is disabled on the protected sheet “'+s.name+'”.');
}
function requireUnprotected(s){
  if(sheetProtected(s))throw Error('Unprotect “'+s.name+'” to change this setting.');
}
function protectionSnapshot(){
  if(!book.structure?.lockStructure&&!book.sheets.some(sheetProtected))return null;
  return {id:book._id,tabs:book.sheets.slice()};
}
function checkProtection(before,snapshot,authorized){
  if(!snapshot||snapshot.id!==book._id)return;
  if(before.structure?.lockStructure&&(before.sheets.length!==book.sheets.length||before.sheets.some((s,i)=>{
    const next=book.sheets[i];return s.name!==next.name||s.hidden!==next.hidden;
  })))throw Error('The workbook structure is protected. Unprotect it to change tabs.');
  for(const [i,s] of before.sheets.entries()){
    if(!sheetProtected(s))continue;
    const same=snapshot.tabs[i],next=book.sheets.includes(same)?same:book.sheets.find(t=>t.name===s.name);
    if(!next)continue; // Deleting a tab is governed by workbook structure.
    if(authorized===same&&!protectedPassword(s)&&!sheetProtected(next))continue;
    compareProtected(s,next);
  }
}
// Manual edits use requireWritable before the edit. Inspect a completed
// transaction as well so an indirect change (paste, macro, table expansion,
// query refresh or a write from another sheet) is rejected atomically.
function compareProtected(s,next){
  const same=(a,b)=>a===b||JSON.stringify(a)===JSON.stringify(b);
  const changed=k=>!same(s[k],next[k]);
  const check=(action,...keys)=>{if(isRestricted(s,action)&&keys.some(changed))requireAction(s,action)};
  if(['protection','protectedRanges','columnStyles','rowStyles','merges','validations','rules','whatIf'].some(changed))requireUnprotected(s);
  check('formatCells','styles','runs');check('formatRows','heights','hiddenRows');
  check('formatColumns','widths','hiddenCols');check('sort','sortState','filterSort');
  check('objects','notes','noteDetails','threads','plots','drawings','sparklines','slicers','controls','shapes');
  check('scenarios','scenarios');check('autoFilter','filters','filter','autoFilter','savedFilterRows','advanced');
  check('insertHyperlinks','links');check('pivotTables','pivot','pivotViews');
  if(changed('outline'))requireUnprotected(s);
  if(changed('tables')){
    const structural=t=>t?.map(({filters,sortState,filterSort,...definition})=>definition);
    if(!same(structural(s.tables),structural(next.tables)))requireUnprotected(s);
    for(const [j,t] of (s.tables||[]).entries()){
      const other=next.tables[j];
      if(!same(t.filters,other.filters))requireAction(s,'autoFilter');
      if(!same(t.sortState,other.sortState))requireAction(s,'sort');
    }
  }
  if(changed('styles')){
    for(const id of new Set([...Object.keys(s.styles),...Object.keys(next.styles)])){
      if(s.styles[id]?.locked!==next.styles[id]?.locked||s.styles[id]?.hideFormula!==next.styles[id]?.hideFormula)
        requireUnprotected(s);
    }
  }
  for(const k of ['readings','pictures']){
    if(!changed(k))continue;
    for(const id of new Set([...Object.keys(s[k]||{}),...Object.keys(next[k]||{})]))
      if(!same(s[k]?.[id],next[k]?.[id]))requireWritable(s,...position(id));
  }
  for(const [x,y,v] of entries(s))if(next.rows[y]?.[x]!==v)requireWritable(s,x,y);
  for(const [x,y,v] of entries(next))if(s.rows[y]?.[x]!==v)requireWritable(s,x,y);
}
function protectedTab(dir){
  const s=current();
  if(!sheetProtected(s)||isRestricted(s,'selectUnlockedCells'))return false;
  // Sparse input forms can put editable cells far beyond the mounted window.
  const choices=[];
  for(const [id,st] of Object.entries(s.styles)){
    if(st.locked!==false)continue;
    const [x,y]=position(id);
    if(!gridState.x.hidden(x)&&!gridState.y.hidden(y))choices.push(y*maxCols+x);
  }
  if(!choices.length)return false;
  const index=a.y*maxCols+a.x;
  choices.sort((a,b)=>a-b);
  const pos=lowerBound(choices,index+(dir>0?1:0))+(dir<0?-1:0);
  const key=choices[(pos+choices.length)%choices.length];
  select(key%maxCols,Math.floor(key/maxCols));return true;
}
function preserveCellLock(x,y,style){
  const s=current(),addr=ref(x,y),prior=s.styles[addr];
  if(sheetProtected(s)&&isRestricted(s,'formatCells'))return;
  const next={...style};
  if(sheetProtected(s)){
    for(const k of ['locked','hideFormula']){
      if(prior?.[k]!=null)next[k]=prior[k];else delete next[k];
    }
  }
  if(Object.keys(next).length)s.styles[addr]=next;else delete s.styles[addr];
}
function worksheetStatus(){
  const s=current(),locked=!editableCell(s,a.x,a.y);
  const type=model.getCellArrayStructure(book.index,a.y+1,a.x+1),fixed=type.ArrayAnchor||type.ArrayChild;
  bar.readOnly=locked||!!type.ArrayChild;
  bar.setAttribute('aria-readonly',String(bar.readOnly));
  bar.value=displayedSource(a.x,a.y);
  if(fixed&&!concealedCell(s,a.x,a.y)){
    const [x,y]=arrayAround();
    bar.value=displayedSource(x,y);
  }
  bar.placeholder=concealedCell(s,a.x,a.y)?'Hidden on protected sheet':locked?'Locked cell':'';
  for(const tab of $('tabs').querySelectorAll('[data-sheet]')){
    const n=Number(tab.dataset.sheet);
    const flag=sheetProtected(book.sheets[n]);
    tab.classList.toggle('protected-tab',flag);
    if(flag)tab.title=book.sheets[n].name+' · Protected';
  }
  return sheetProtected(s)?locked?'Locked cell':'Editable input':
    fixed?'Fixed array '+selectionAddress(arrayAround()):'';
}
