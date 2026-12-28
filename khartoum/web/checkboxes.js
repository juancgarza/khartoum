"use strict";
// A cell checkbox is a style on a logical value, independent of validation.
// Keep the older validation control for existing .khartoum workbooks.
function cellCheckState(x,y,style=styleAt(x,y)){
  if(!style.checkbox)return null;
  const cell=model.getCell(book.index,y+1,x+1);
  if(cell&&cell.type!==4&&cell.text!=='')return null;
  const array=model.getCellArrayStructure(book.index,y+1,x+1);
  return {on:cell?.text==='TRUE',formula:!!(array.DynamicChild||array.ArrayChild||/^[=+@]/.test(raw(x,y)))};
}
function insertCheckbox(){
  if(activeBand())throw Error('Select the cells for the checklist, including any blank rows to fill.');
  const delta=[];
  change(()=>{
    updateSelectionStyles((st,x,y)=>{
      st.checkbox=true;
      const merge=mergeAt(x,y);
      if(merge&&(merge[0]!==x||merge[1]!==y))return;
      const state=cellCheckState(x,y,st);
      if(raw(x,y)||!state||state.formula)return;
      set(x,y,'FALSE');delta.push([x,y,'','FALSE']);
    });
  });
  if(delta.length)recordEdits(delta);
}
function toggleChecks(){
  if(activeBand())throw Error('Select the checklist cells to toggle.');
  const edits=[];
  visibleArea((x,y)=>{
    const state=cellCheckState(x,y);
    if(state&&!state.formula)edits.push([x,y,state.on]);
    else if(!state&&validationAt(x,y)?.kind==='checkbox')edits.push([x,y,valueAt(x,y)==='TRUE']);
  });
  if(!edits.length)throw Error('This checkbox is calculated. Edit the source formula to change it.');
  const next=edits.every(([,,on])=>on)?'FALSE':'TRUE';
  editSheets(()=>{for(const [x,y] of edits)set(x,y,next)});
}
function deleteChecks(){
  if(activeBand()||!styleAt(a.x,a.y).checkbox)return false;
  const edits=[];
  let other=false;
  visibleArea((x,y)=>{
    const state=cellCheckState(x,y);
    if(!state||state.formula){other=true;return}
    edits.push([x,y,state.on]);
  });
  if(other||!edits.length)return false;
  if(edits.some(([,,on])=>on))editSheets(()=>{
    for(const [x,y,on] of edits)if(on)set(x,y,'FALSE');
  });
  else{
    const delta=[];
    change(()=>{
      updateSelectionStyles((st,x,y)=>{
        delete st.checkbox;
        if(raw(x,y))delta.push([x,y,raw(x,y),'']);
        set(x,y,'');
      });
    });
    if(delta.length)recordEdits(delta);
  }
  return true;
}
function paintCheckbox(td,span,x,y,checked,formula){
  const check=element('input','cell-check');
  check.type='checkbox';check.checked=checked;
  check.setAttribute('aria-label','Checkbox '+ref(x,y));
  check.disabled=formula||!editableCell(current(),x,y);
  if(formula)check.title='Calculated checkbox';
  check.onpointerdown=e=>e.stopPropagation();
  check.onchange=()=>attempt(()=>{
    select(x,y,false,false);
    try{editSheets(()=>set(x,y,check.checked?'TRUE':'FALSE'))}
    catch(error){check.checked=checked;throw error}
    finally{focusGrid()}
  });
  span.replaceChildren(check);
}
// A new table row can inherit boolean formatting from the column above.
// Never replace a value or a calculated column formula with a default.
function extendCheckbox(x,y,top){
  const s=current();
  if(y<=top||!sheetCellStyle(s,x,y-1).checkbox||s.styles[ref(x,y)]&&!sheetCellStyle(s,x,y).checkbox)return;
  editCellStyle(s,x,y).checkbox=true;
  if(!raw(x,y))put(s,x,y,'FALSE');
}
function tableChecks(s,t,index){
  const [l,top,,end]=tableBody(t);
  if(top>end)return false;
  for(let y=top;y<=end;y++)if(!sheetCellStyle(s,l+index,y).checkbox)return false;
  return true;
}
