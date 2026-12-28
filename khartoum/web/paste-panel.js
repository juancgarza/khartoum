"use strict";
function pasteDialog(){
  const clip=clipboard;
  if(!clip||clip.cut)throw Error('Copy cells in Khartoum before using Paste Special.');
  const box=element('div','special-options');
  box.setAttribute('role','radiogroup');box.setAttribute('aria-label','Paste');
  const op=selectInput('Operation',[['none','None'],['add','Add'],['subtract','Subtract'],['multiply','Multiply'],['divide','Divide']]);
  const skip=checkBox('Skip blanks'),transpose=checkBox('Transpose');
  const choice=()=>box.querySelector('input:checked').value;
  const options=()=>({mode:choice(),skip:skip.el.checked,transpose:transpose.el.checked&&!transpose.el.disabled,
    operation:op.disabled?'none':op.value});
  const ui=panel('Paste Special','Paste',()=>pasteCells(options(),clip));
  ui.dialog.classList.add('special-dialog','paste-dialog');
  let first;
  for(const [id,text] of pasteKinds){
    if(clip.external&&(['formulas','formulasNumbers','comments','validation','merge','link'].includes(id)||
      ['widths','sourceWidths'].includes(id)&&!clip.widths.some(Boolean)))continue;
    const row=element('label','check'),radio=document.createElement('input');
    radio.type='radio';radio.name='paste-mode';radio.value=id;
    if(!first){first=radio;radio.checked=true}
    row.append(radio,text);box.append(row);
  }
  const target=element('div','paste-target'),help=element('small');
  const groupBox=group(labelled('Operation',[op]),skip.row,transpose.row);
  groupBox.classList.add('paste-choices');
  const controls=element('div','special-controls');
  controls.append(groupBox,help);
  ui.content.append(target,box,controls);
  if(clip.external&&clip.count){
    const review=action('Review '+clip.count+(clip.count===1?' formula…':' formulas…'),()=>attempt(()=>{
      clipboardFormulaDialog(clip);ui.dialog.close();
    }));
    ui.content.append(review);
  }
  function update(){
    const mode=choice(),info=pasteOptions(mode);
    op.disabled=!info.canOperate;transpose.el.disabled=info.widths;
    const p=options(),mask=activeAreas();
    const n=clip.cells.length,m=clip.cells[0].length;
    const to=mask?mask.ids.length+' selected cells':selectionAddress();
    target.textContent=clip.source.name+' · '+(p.transpose?m:n)+' rows × '+(p.transpose?n:m)+' columns → '+to;
    const hints={
      all:'Copy cell contents, formatting, comments and notes. Existing input checks still apply.',
      exceptBorders:'Keep the borders at the destination.',
      merge:'Keep existing conditional formatting and add the copied rules.',
      validation:'Replace the input rules on the selected cells. Existing values stay in place.',
      comments:'Replace the notes and comment threads. Existing values stay in place.',
      link:'Create a formula for each copied cell. Edits to the original cells flow through.',
      formats:'Copy cell styles and conditional formatting. Existing values stay in place.',
      widths:'Resize columns to match the original cells.',
      sourceWidths:'Resize the destination columns and paste the copied cells.'
    };
    if(clip.external){
      hints.all='Paste values, number formats, merged cells and text styles. Formulas require review.';
      hints.formats='Apply the copied styles. Keep values and rules already on this sheet.';
      hints.values='Paste the underlying values and keep destination formatting.';
    }
    help.textContent=p.operation==='none'?hints[mode]||'Formulas use relative references. Values keep the current result.':
      'Destination '+pasteOperators[p.operation]+' copied number. Formulas stay live. Text is skipped.';
    ui.message.textContent='';
  }
  ui.content.oninput=update;
  update();ui.open(first);
}

// R1C1 is relative to each destination. Resolve only when the user asks
// to review and apply only explicitly selected formulas in a new undo step.
function clipboardFormulaDialog(clip){
  if(!clip?.external||!clip.count)throw Error('Paste a table with formulas first.');
  if(activeAreas()||activeFilters().length||groupedSheets().length)
    throw Error('Review formulas on a single unfiltered selection and sheet.');
  const [l,t]=rect(),entries=[],selected=new Set();
  safeArea(l,t,l+clip.cells[0].length-1,t+clip.cells.length-1);
  for(const row of clip.cells)for(const c of row){
    if(c.formula)entries.push({x:l+c.x,y:t+c.y,source:c.formula});
  }
  const ui=panel('Clipboard formulas','Apply selected',()=>{
    if(!selected.size)throw Error('Select a formula to apply.');
    writeCells(()=>{
      for(const item of selected)set(item.x,item.y,item.formula);
    });
    notice('Applied '+selected.size+(selected.size===1?' formula':' formulas')+'.');
  });
  ui.dialog.classList.add('clipboard-formulas');
  const list=element('div','clipboard-list'),status=element('small'),pageSize=20;
  const prev=action('Previous',()=>{start-=pageSize;show()}),next=action('Next',()=>{start+=pageSize;show()});
  const toggle=checkBox(entries.length<=pageSize?'Select all':'Select this page'),count=element('small');
  const groupRow=group(toggle.row,element('div','grow'),count);
  status.setAttribute('aria-live','polite');count.setAttribute('aria-live','polite');
  const nav=group(prev,status,next);
  ui.content.append(element('small','','Check the destination and formula before replacing a value on '+current().name+
    '. Only apply formulas you trust.'),groupRow,list,nav);
  nav.hidden=entries.length<=pageSize;groupRow.hidden=entries.length===1;
  let start=0;
  function show(){
    list.replaceChildren();list.scrollTop=0;
    const page=entries.slice(start,start+pageSize),rows=[];
    function update(){
      count.textContent=selected.size+' of '+entries.length+' selected';
      const all=page.every(item=>selected.has(item));
      toggle.el.checked=all;toggle.el.indeterminate=!all&&page.some(item=>selected.has(item));
      ui.message.textContent='';
    }
    prev.disabled=!start;next.disabled=start+page.length>=entries.length;
    status.textContent=(start+1)+'–'+(start+page.length)+' of '+entries.length;
    toggle.el.onchange=()=>{
      for(const [el,item] of rows){
        el.checked=toggle.el.checked;
        if(el.checked)selected.add(item);else selected.delete(item);
      }
      update();
    };
    for(const item of page){
      const {x,y,source}=item;
      item.formula??=canonicalFormula(source,x,y,true,false);
      const label=ref(x,y),choice=checkBox('',selected.has(item));
      choice.el.onchange=()=>{if(choice.el.checked)selected.add(item);else selected.delete(item);update()};
      const before=valueAt(x,y);
      const detail=element('div','clipboard-formula');
      detail.append(element('code','',item.formula),
        element('small','',before?'Replaces '+(before.length>120?before.slice(0,117)+'…':before):'Currently blank'));
      choice.row.append(element('strong','',label),detail);
      list.append(choice.row);rows.push([choice.el,item]);
    }
    update();
  }
  show();ui.open(list.querySelector('input'));
}
