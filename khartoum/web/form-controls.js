"use strict";
// Excel form controls float over the grid. They have their own state until
// linked to a cell. List and option controls store one-based positions.
const formKinds=[
  ['CheckBox','Check box'],['Radio','Option button'],['GBox','Group box'],['Drop','Combo box'],
  ['List','List box'],['Spin','Spin button'],['Scroll','Scroll bar'],['Button','Button'],['Label','Label']
];
const formKind=k=>formKinds.find(([id])=>id===k)?.[1];
const formPicker=k=>k==='Drop'||k==='List';
const formStepper=k=>k==='Spin'||k==='Scroll';
const formToggle=k=>k==='CheckBox'||k==='Radio';
const formPassive=k=>k==='Label'||k==='GBox';
const formNamed=(name,s=current())=>s.controls?.find(p=>p.name.toLowerCase()===name.toLowerCase());
function uniqueControlName(s,value){
  const label=(value||'Control').trim().slice(0,240)||'Control';
  let name=label,n=1;
  while(formNamed(name,s))name=label+' '+(++n);
  return name;
}
function validateObjects(s){
  if(s.controls!=null&&(!Array.isArray(s.controls)||s.controls.length>1024))
    throw Error('A sheet can hold up to 1,024 form controls.');
  const names=new Set();
  for(const p of s.controls||[]){
    validateObjectAnchor(p);
    if(!formKind(p.kind)||typeof p.name!=='string'||!p.name.trim()||p.name.length>255||names.has(p.name.toLowerCase()))
      throw Error('Choose a unique name for each control.');
    names.add(p.name.toLowerCase());
    for(const key of ['caption','group','items','link','script'])
      if(p[key]!=null&&(typeof p[key]!=='string'||p[key].length>8192))throw Error('Invalid form control text.');
    if(!Number.isInteger(p.value)||p.value<0||p.value>65535)throw Error('Choose a whole number between 0 and 65,535.');
    if(formStepper(p.kind)){
      if(![p.min,p.max,p.step,p.page].every(n=>Number.isInteger(n)&&n>=0&&n<=65535)||p.min>=p.max||p.step<1||p.page<1)
        throw Error('Use positive steps and a larger maximum. Limits must be whole numbers from 0 to 65,535.');
      if(p.value<p.min||p.value>p.max)throw Error('Use a starting value within the limits.');
    }
    if(p.lines!=null&&(!Number.isInteger(p.lines)||p.lines<1||p.lines>255))throw Error('Enter 1 to 255 list rows.');
    if(p.kind==='CheckBox'&&p.value>2||p.kind==='Radio'&&p.value>1)throw Error('Invalid selection.');
  }
}
function validateObjectAnchor(p){
  if(!p||![p.x,p.y,p.dx,p.dy,p.width,p.height].every(Number.isInteger)||p.x<0||p.x>=maxCols||
    p.y<0||p.y>=maxRows||p.width<1||p.height<1||p.width>16384||p.height>16384||
    Math.abs(p.dx)>32768||Math.abs(p.dy)>32768)throw Error('Use a cell anchor and dimensions between 1 and 16,384 pixels.');
}
function groupOptions(s,p){
  return s.controls.filter(q=>q.kind==='Radio'&&q.group===p.group);
}
function formAddress(text,index=book.index,list=false){
  const target=sourceArea(text,index);
  const [l,t,r,d]=target.range;
  if(list){
    if(l!==r&&t!==d)throw Error('Choose a single row or column for the list.');
    safeArea(l,t,r,d,10000);
  }else if(l!==r||t!==d)throw Error('Choose one linked cell.');
  return target;
}
function formChoices(p,index=book.index,budget){
  if(!p.items)return [];
  const {i,range:[l,t,r,d]}=formAddress(p.items,index,true);
  const options=[];
  if(budget&&(budget.remaining-=(d-t+1)*(r-l+1))<0)throw Error('Too many choices on the same sheet.');
  for(let y=t;y<=d;y++)for(let x=l;x<=r;x++)options.push(model.getFormattedCellValue(i,y+1,x+1));
  return options;
}
function controlState(p,index=book.index){
  const s=book.sheets[index];
  const options=p.kind==='Radio'?groupOptions(s,p):null;
  const link=options?.[0]?.link||p.link;
  let target,problem='',locked=false;
  let value=options?options.findIndex(q=>q.value===1)+1:p.value;
  if(link){
    try{
      target=formAddress(link,index);
      const {i,range:[x,y]}=target,tab=book.sheets[i];
      const input=tab.rows[y]?.[x]||'',cell=model.getCell(i,y+1,x+1);
      const array=model.getCellArrayStructure(i,y+1,x+1);
      locked=!editableCell(tab,x,y)||/^[=+@]/.test(input)||!!(array.DynamicChild||array.ArrayChild);
      if(cell&&cell.text!==''){
        if(p.kind==='CheckBox')value=cell.type===4?Number(cell.text==='TRUE'):cell.type===1?Number(+cell.text!==0):2;
        else value=cell.type===1?Math.round(+cell.text):0;
      }
      if(locked)problem='The linked cell is locked or calculated.';
    }catch{problem='Choose a valid linked cell.';locked=true}
  }
  if(formStepper(p.kind))value=Math.min(p.max,Math.max(p.min,value));
  const ordinal=options?options.indexOf(p)+1:null;
  return {target,problem,locked,value,link,ordinal,on:options?ordinal===value:value===1};
}
function useControl(index,next){
  const s=current(),p=s.controls[index],state=controlState(p);
  if(state.locked)throw Error(state.problem);
  if(!Number.isInteger(next))throw Error('Choose a value from the control.');
  if(p.kind==='CheckBox'&&![0,1].includes(next)||formStepper(p.kind)&&(next<p.min||next>p.max)||
    formPicker(p.kind)&&!(next>0&&next<=formChoices(p).length)||p.kind==='Radio'&&next!==state.ordinal)
    throw Error('Choose a value within the control limits.');
  if(state.target){
    const {i,range:[x,y]}=state.target;
    const text=p.kind==='CheckBox'?next?'TRUE':'FALSE':String(next);
    const tab=book.sheets[i],before=tab.rows[y]?.[x]||'';
    change(()=>{
      // Editing through a linked control follows the same validation,
      // protection and undo path as data entry. Restore the tab on error.
      const owner=book.index;
      try{
        book.index=i;
        set(x,y,text);
        if(owner!==i&&tab.tables?.length&&before!==text)tableInputChanges(tab,[[x,y,before,text]]);
      }finally{book.index=owner}
    });
    if(before!==text&&recording){
      const owner=book.index;
      try{book.index=i;recordEdits([[x,y,before,text]])}finally{book.index=owner}
    }
  }else change(()=>{
    if(p.kind==='Radio')for(const item of groupOptions(s,p))item.value=Number(item===p);
    else p.value=next;
  },true);
}
function assignControl(index,next){
  const s=current();
  change(()=>{
    const items=s.controls??=[];
    const previous=items[index];
    if(next.link)formAddress(next.link);
    if(formPicker(next.kind)){
      const values=formChoices(next);
      if(!values.length)throw Error('Choose an input range for the list.');
      if(!next.link&&next.value>values.length)throw Error('The current position exceeds the length of the list.');
    }
    if(previous?.kind==='GBox'&&next.kind==='GBox')for(const p of items)
      if(p.kind==='Radio'&&p.group===previous.name)p.group=next.name;
    if(previous)items[index]=next;else items.push(next);
    if(next.kind==='Radio'){
      const others=groupOptions(s,next);
      for(const other of others){
        if(next.value)other.value=Number(other===next);
        if(next.link)other.link=next.link;else delete other.link;
      }
    }
    validateObjects(s);
  },true);
}
function removeControl(index){
  change(()=>current().controls.splice(index,1),true);
}
function openControlScript(p){
  const script=book.macros?.find(m=>m.name===p.script);
  if(!script)throw Error('Assign a saved Blood macro in Form controls.');
  // Give the user the same source review and preview dialog as Macros.
  // Opening a button never runs its script or imports VBA.
  showMacroEditor(script);
}
