"use strict";
function objectDimensions(p){
  const home=ref(p.x,p.y),anchor=textInput('Anchor cell',home);
  const width=textInput('Width',p.width,'number'),height=textInput('Height',p.height,'number');
  for(const input of [width,height]){input.min=1;input.max=16384}
  const row=group(labelled('Anchor cell',[anchor]),labelled('Width (px)',[width]),labelled('Height (px)',[height]));
  return {row,width,height,read(){
    if(!isA1Address(anchor.value.trim()))throw Error('Choose a top-left cell such as B2.');
    const [x,y]=position(anchor.value.trim().toUpperCase().replaceAll('$',''));
    const next={x,y,dx:x===p.x?p.dx:0,dy:y===p.y?p.dy:0,width:+width.value,height:+height.value};
    validateObjectAnchor(next);
    return next;
  }};
}
function newControlSize(kind){
  return ({Spin:[32,50],Scroll:[208,32],List:[190,112],GBox:[240,145],Radio:[172,26],
    CheckBox:[156,28],Button:[158,36]})[kind]||[164,32];
}
function controlPanel(index=-1){
  const s=current(),prior=s.controls?.[index];
  const k=prior?.kind||'CheckBox';
  const ui=panel('Form controls',prior?'Save changes':'Insert control',()=>{
    const kind=type.value,passive=formPassive(kind),button=kind==='Button';
    const next={...size.read(),kind,name:name.value.trim(),caption:caption.value.trim(),value:0};
    if(!passive&&!button&&link.value.trim())next.link=refInput(link);
    if(!print.el.checked)next.print=false;
    if(formToggle(kind))next.value=+checked.value;
    if(kind==='Radio')next.group=options.value.trim()||'Options';
    if(button&&script.value)next.script=script.value;
    if(formPicker(kind)){
      next.items=refInput(items);next.value=+positionInput.value;
      if(kind==='Drop')next.lines=prior?.lines||8;
    }
    if(formStepper(kind)){
      Object.assign(next,{min:+low.value,max:+high.value,step:+increment.value,page:+page.value,value:+positionInput.value,
        horizontal:kind==='Scroll'&&horizontal.el.checked});
    }
    assignControl(index,next);
    revealCell(next.x,next.y);
  });
  ui.dialog.classList.add('object-panel','form-controls-panel');
  const refInput=field=>field.value.trim().replace(/^=/,'');
  const selector=selectInput('Select control',[[-1,'New control'],...(s.controls||[]).map((p,j)=>[j,p.name+' · '+formKind(p.kind)])],index);
  selector.onchange=()=>{ui.dialog.close();controlPanel(+selector.value)};
  const type=selectInput('Control type',formKinds,k);
  const unique=kind=>uniqueControlName(s,formKind(kind));
  const name=textInput('Control name',prior?.name||unique(k));
  const caption=textInput('Caption',prior?.caption??'Done');
  const link=textInput('Linked cell',prior?.link||'');
  const items=textInput('Input range',prior?.items||'');
  const options=textInput('Option group',prior?.group||s.controls?.findLast(v=>v.kind==='GBox')?.name||'Options');
  const groups=element('datalist');groups.id='control-groups';
  for(const v of new Set((s.controls||[]).map(p=>p.kind==='GBox'?p.name:p.group).filter(Boolean)))groups.append(new Option(v,v));
  options.setAttribute('list',groups.id);
  const script=selectInput('Assigned macro',[['','Unassigned'],...(book.macros||[]).map(m=>[m.name,m.name])],prior?.script||'');
  const checked=selectInput('Initial state',[[0,'Off'],[1,'On'],[2,'Mixed']],prior?.value||0);
  const num=(label,v,min=0)=>{
    const input=textInput(label,v,'number');input.min=min;input.max=65535;return input;
  };
  const positionInput=num('Current value',prior?.value??0);
  const low=num('Minimum',prior?.min??0),high=num('Maximum',prior?.max??100);
  const increment=num('Step',prior?.step??1,1),page=num('Page change',prior?.page??10,1);
  const print=checkBox('Print with sheet',prior?.print!==false);
  const horizontal=checkBox('Horizontal',prior?.horizontal??true);
  const [width,height]=newControlSize(k);
  const size=objectDimensions(prior||{x:a.x,y:a.y,dx:3,dy:3,width,height});
  const info=element('p','object-hint');
  const file=labelled('Select control',[selector]);
  if(s.controls?.length)ui.content.append(file);
  const typeRow=group(labelled('Control type',[type]),labelled('Control name',[name]));
  const text=labelled('Caption',[caption]),bind=labelled('Linked cell',[link]);
  const choice=labelled('Initial state',[checked]),input=labelled('Input range',[items]);
  const groupField=labelled('Option group',[options,groups]);
  const assignment=labelled('Assigned macro',[script]);
  const optionsRow=group(groupField,choice),settings=group(labelled('Minimum',[low]),labelled('Maximum',[high]),labelled('Step',[increment]));
  const now=labelled('Current value',[positionInput]),pages=labelled('Page change',[page]);
  const numericRow=group(now,pages),fields=group(bind,input);
  ui.content.append(typeRow,text,fields,optionsRow,settings,numericRow,assignment,info,size.row,group(print.row,horizontal.row));
  if(prior){
    const remove=action('Remove',()=>{removeControl(index);ui.dialog.close()},'remove-object','Trash2');
    ui.footer.prepend(remove);
  }
  function refresh(changeKind=false){
    const k=type.value,stat=formStepper(k),list=formPicker(k),other=formPassive(k)||k==='Button';
    if(changeKind){
      name.value=unique(k);
      caption.value=({CheckBox:'Done',Radio:'Option',Button:'Review changes',GBox:'Choose one',Label:'Label'})[k]||'';
      [size.width.value,size.height.value]=newControlSize(k);
      if(checked.value==='2'&&k==='Radio')checked.value='0';
    }
    text.hidden=stat||list;fields.hidden=other;
    input.hidden=!list;assignment.hidden=k!=='Button';
    optionsRow.hidden=!formToggle(k);groupField.hidden=k!=='Radio';
    checked.options[2].hidden=k==='Radio';
    if(!formToggle(k))checked.value='0';
    settings.hidden=!stat;numericRow.hidden=!stat&&!list;pages.hidden=k!=='Scroll';
    horizontal.row.hidden=k!=='Scroll';
    for(const field of [low,high,increment,page,positionInput])field.disabled=!!field.closest('[hidden]');
    now.firstChild.textContent=list?'Initial position (0 for none)':'Current value';
    items.placeholder='A2:A10 or a range name';link.placeholder='Optional · B2 or Sheet2!B2';
    info.textContent=({
      CheckBox:'Writes TRUE or FALSE. A linked cell supplies the current state.',
      Radio:'Use the same group and link for related buttons. The cell holds the selected position, starting at 1.',
      GBox:'Place related option buttons inside this frame. Choose its name as their option group.',
      Button:'Choose a saved Blood macro. Clicking the button opens the script for review. Excel exports omit the script.',
      Label:'Move the label with its grip, or set the anchor and size below.'
    })[k]||(list?'Select one row or column of up to 10,000 choices. The linked cell receives the position, starting at 1.':
      'The control reads the linked cell and writes whole numbers within the limits.');
  }
  options.onchange=()=>{
    const other=s.controls?.find(p=>p.kind==='Radio'&&p.group===options.value);
    if(other)link.value=other.link||'';
  };
  type.onchange=()=>refresh(true);
  refresh();ui.open(prior?name:type);
}
