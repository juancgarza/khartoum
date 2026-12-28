'use strict';
// Grouped worksheets share edits at the active sheet's addresses. Use
// names on disk so tab reordering cannot select a different destination.
function groupableSheets(source=book){
  return source.sheets.flatMap((s,i)=>s.hidden||s.chartSheet?[]:[i]);
}
function groupedSheets(source=book){
  const names=source.selectedSheets;
  if(!Array.isArray(names)||names.length<2)return [];
  const available=groupableSheets(source),set=new Set(names);
  const indices=available.filter(i=>set.has(source.sheets[i].name));
  return indices.length===names.length&&indices.includes(source.index)?indices:[];
}
function setSheetSelection(indices){
  const keep=groupableSheets().filter(i=>indices.includes(i));
  if(keep.length>1&&keep.includes(book.index))book.selectedSheets=keep.map(i=>book.sheets[i].name);
  else delete book.selectedSheets;
}
function paintSheetSelection(){
  const selected=groupedSheets(),badge=$('groupedSheets');
  // A temporary cross-sheet visit during formula entry is not navigation.
  if(!selected.length&&!formulaHome)delete book.selectedSheets;
  const visible=selected.length>1&&!formulaHome;
  badge.hidden=!visible;
  for(const el of $('tabs').querySelectorAll('[data-sheet]')){
    const i=Number(el.dataset.sheet),inGroup=visible&&selected.includes(i);
    el.classList.toggle('grouped',inGroup);
    el.classList.toggle('chart-tab',!!book.sheets[i].chartSheet);
    if(visible)el.setAttribute('aria-pressed',String(inGroup));else el.removeAttribute('aria-pressed');
  }
  if(!visible)return;
  badge.textContent=selected.length+' sheets ×';
  badge.title='Editing '+book.selectedSheets.join(', ')+'. Click to ungroup.';
  badge.setAttribute('aria-label','Ungroup '+selected.length+' worksheets');
  badge.onclick=ungroupSheets;
  document.title=book.name+' [Group] · Khartoum';
}
const sheetEnds=new WeakMap();
function chooseSheets(indices,end=book.index){
  setSheetSelection(indices);
  sheetEnds.set(book,end);
  render();save();focusGrid();
  if(book.selectedSheets)notice('Editing '+book.selectedSheets.length+' worksheets together');
}
function ungroupSheets(){chooseSheets([]);notice('Editing '+current().name+' only')}
function selectAllSheets(){chooseSheets(groupableSheets())}
function extendSheets(end,append=false){
  const home=book.index;
  const selection=groupableSheets().filter(i=>i>=Math.min(home,end)&&i<=Math.max(home,end));
  chooseSheets(append?[...groupedSheets(),...selection]:selection,end);
}
function adjacentSheetGroup(step){
  if(current().chartSheet)return;
  const available=groupableSheets(),list=groupedSheets();
  const last=sheetEnds.get(book),from=list.includes(last)?last:book.index;
  const end=available[available.indexOf(from)+step];
  if(end!=null)extendSheets(end);
}
function chooseSheetTab(i,el,e){
  if(formulaHome)return;
  if(e&&(cmdKey(e)||e.shiftKey)){
    if(current().chartSheet||book.sheets[i].chartSheet)throw Error('Select worksheet tabs to edit a group.');
    if(e.shiftKey){extendSheets(i,cmdKey(e));return}
    const group=groupedSheets(),list=group.length?group:[book.index];
    if(!list.includes(i))chooseSheets([...list,i],i);
    else if(list.length>1){
      const rest=list.filter(k=>k!==i);
      if(i===book.index)switchTo(rest[0],true);
      chooseSheets(rest,rest.at(-1));
    }
    return;
  }
  if(i===book.index)tabMenu(el,i);else switchTo(i);
}
function groupingOptions(){
  if(current().chartSheet||groupableSheets().length<2)return [];
  return [
    ...(groupedSheets().length?[
      ['Ungroup sheets',ungroupSheets,'X'],
      ['Fill across worksheets…',fillAcrossDialog,'Copy']
    ]:[]),
    ['Group worksheets…',sheetGroupDialog,'Sheet'],['Select all sheets',selectAllSheets,'ListChecks']
  ];
}
function sheetGroupDialog(){
  const options=[],selected=groupedSheets();
  const ui=panel('Group worksheets','Group',()=>chooseSheets(options.filter(o=>o.el.checked).map(o=>o.i)));
  const list=element('div','sheet-group-list'),total=element('small');
  total.setAttribute('role','status');
  const refresh=()=>{
    const n=options.filter(o=>o.el.checked).length;
    total.textContent=n+' selected';
    ui.ok.disabled=n<2;
  };
  const toggle=all=>{for(const o of options)if(!o.el.disabled)o.el.checked=all;refresh()};
  for(const i of groupableSheets()){
    const choice=checkBox(book.sheets[i].name,i===book.index||selected.includes(i));
    choice.el.disabled=i===book.index;
    choice.el.onchange=refresh;options.push({i,...choice});list.append(choice.row);
  }
  ui.content.append(element('p','','Type, clear, fill, paste or format cells at the same addresses. The current worksheet stays selected.'),
    group(action('All',()=>toggle(true)),action('Current only',()=>toggle(false)),flexSpace(),total),list,
    element('small','','Ctrl+click tabs to toggle sheets. Shift+click selects a range. Click the group count to ungroup.'));
  refresh();ui.open(options.find(o=>!o.el.disabled)?.el);
}

// Perform one workbook mutation, validate the final state, then make a
// single undo entry. Always restore the active tab on a failed edit.
let groupFilterMask=null;
function editingFiltered(){return groupFilterMask??(activeFilters().length>0)}
function changeSheets(fn,visual=false,others=false){
  const group=groupedSheets();
  if(!group.length)return change(fn,visual);
  const home=book.index,prior=pendingEdits,edits=[];
  const targets=group.filter(i=>i!==home);
  if(!others)targets.unshift(home);
  const inView=editingFiltered();
  try{
    change(()=>{
      const activeValues=values,previous=tableWrites;
      try{
        tableWrites=null;groupFilterMask=inView;
        for(const i of targets){
          book.index=i;values=[];
          const delta=pendingEdits=[];
          try{
            fn();
            pendingEdits=null;
            if(delta.length&&current().tables?.length)tableInputChanges(current(),delta);
            for(const item of delta)edits.push([...item,i]);
          }catch(error){throw Error(current().name+' · '+error.message)}
        }
      }finally{
        book.index=home;values=activeValues;tableWrites=previous;groupFilterMask=null;
        pendingEdits=edits;
      }
    },visual);
    if(edits.length)recordEdits(edits.filter(row=>row[4]===home));
  }finally{pendingEdits=prior}
}
function editSheets(fn){
  if(groupedSheets().length)return changeSheets(fn);
  return writeCells(fn);
}
function fillAcrossDialog(){
  requireRectangle();
  if(!groupedSheets().length)throw Error('Select more than one worksheet first.');
  const mode=selectInput('Fill across',[['all','Contents and formats'],['formulas','Contents only'],['formats','Formats only']],'all');
  const names=book.selectedSheets.filter(n=>n!==current().name);
  const ui=panel('Fill across worksheets','Fill',()=>{
    const clip=captureRange(false,true);
    pasteCells(mode.value,clip,true);
  });
  ui.content.append(element('strong','',current().name+' · '+selectionAddress()),
    labelled('Copy to the same cells on the other sheets',[mode]),
    element('p','','Replace the selection on '+names.join(', ')+'. Formulas will use each sheet’s own cells.'));
  ui.open(mode);
}
