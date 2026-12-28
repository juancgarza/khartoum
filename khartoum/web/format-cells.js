"use strict";
// Apply only the fields the user changed. Adjusting the indent on a mixed
// selection, for instance, must leave every cell's number format intact.
function applyCellFields(changes,borders){
  if(!Object.keys(changes).length&&!borders)return;
  const s=current();
  if(Object.keys(changes).some(k=>!['locked','hideFormula'].includes(k))||borders)requireAction(s,'formatCells');
  if('locked' in changes||'hideFormula' in changes)requireUnprotected(s);
  changeSheets(()=>updateSelectionStyles((style,x,y)=>{
    for(const [key,value] of Object.entries(changes)){
      if(value==null||value==='')delete style[key];
      else style[key]=value;
    }
    if(borders)applyBorderFields(style,borders,x,y);
  },{runs:(x,y)=>changeRunDefaults(x,y,changes),boundary:['outside','inside'].includes(borders?.preset)}),true);
}
function applyBorderFields(style,command,x,y,preview=false){
  const {sides,preset,stroke}=command;
  const edges=style.border&&!style.edges?Object.fromEntries(['left','top','right','bottom'].map(k=>[k,{style:'thin',color:'#697d75'}])):{...style.edges};
  delete style.border;
  if(preset==='none'){delete style.edges;return}
  for(const [k,[dx,dy]] of Object.entries({left:[-1,0],top:[0,-1],right:[1,0],bottom:[0,1]})){
    const inside=preview?false:selectedCell(x+dx,y+dy);
    if(preset==='all'||preset==='outside'&&!inside||preset==='inside'&&(inside||preview)||preset==='custom'&&sides[k])
      edges[k]={...stroke};
    else if(preset==='custom')delete edges[k];
  }
  if(preset==='custom'){
    if(sides.up||sides.down)edges.diagonal={...stroke,up:!!sides.up,down:!!sides.down};
    else delete edges.diagonal;
  }
  if(Object.keys(edges).length)style.edges=edges;else delete style.edges;
}
function formatCellsDialog(initial='Number',editor=null){
  const ui=panel(editor?.title||'Format cells',editor?'Save style':'Apply',submit);
  const base=editor?.item.format||styleAt(a.x,a.y),changes={},parts=[],readonly=!editor&&sheetProtected(current());
  const definition=editor?styleFields(ui,editor):null;
  const address=element('span','sample-address',displayedAddress([a.x,a.y,a.x,a.y]));
  const tabs=element('div','cell-tabs'),sample=element('div','cell-sample');
  const sampleBody=element('div','sample-body');
  const previewNote=element('small','sample-detail');
  const actions=element('div','format-pages');
  const live=element('div','sample-grid');
  const text=valueAt(a.x,a.y),n=numberAt(a.x,a.y,text);
  let borders=null,active=0;
  function showPage(i,focus=false){
    active=i;
    for(const [j,{button,page}] of parts.entries()){
      button.setAttribute('aria-selected',String(j===i));button.tabIndex=j===i?0:-1;
      page.hidden=j!==i;
    }
    if(focus)parts[i].button.focus();
    preview();
  }
  function page(name){
    const j=parts.length,button=action(name,()=>showPage(j)),page=element('div','format-page');
    button.id='cell-tab-'+j;page.id='cell-page-'+j;
    button.setAttribute('aria-controls',page.id);button.setAttribute('role','tab');
    page.setAttribute('aria-labelledby',button.id);page.setAttribute('role','tabpanel');
    button.onkeydown=e=>{
      if(!['ArrowLeft','ArrowRight','Home','End'].includes(e.key))return;
      e.preventDefault();
      const last=parts.length-1;
      showPage(e.key==='Home'?0:e.key==='End'?last:(j+parts.length+(e.key==='ArrowRight'?1:-1))%parts.length,true);
    };
    if(name===initial)active=j;
    parts.push({button,page,name});tabs.append(button);actions.append(page);return page;
  }
  function update(values){
    Object.assign(changes,values);
    definition?.include(values);
    preview();
  }
  function preview(){
    ui.message.textContent='';
    const style={...base,...changes},numberPage=parts[active]?.name==='Number';
    if(borders)applyBorderFields(style,borders,a.x,a.y,true);
    const label=n==null&&model.getCellType(book.index,a.y+1,a.x+1)===2&&/[;@]/.test(style.numFmt||'');
    let value=text||'Khartoum',sampleNumber=n;
    if(label)value=formattedLabel(text,style);
    else if(numberPage&&n==null)sampleNumber=Codec.SSF.is_date(decimalFormat(style)||'General')?45200.625-excelOffset():12345.678;
    if(sampleNumber!=null)value=showNumberSeparators(renderedValue(n==null?String(sampleNumber):text,sampleNumber,style),style);
    const cell=element('div','sample-cell'),span=element('span',style.wrap?'wrapped':'',value);
    cell.append(span);sampleBody.replaceChildren(cell);
    Object.assign(cell.style,{
      fontSize:(style.size||13)+'px',fontFamily:style.font||'var(--mono)',
      fontWeight:style.bold?'700':'400',fontStyle:style.italic?'italic':'normal',
      textDecorationLine:[style.underline?'underline':'',style.strike?'line-through':''].join(' ').trim(),
      textDecorationStyle:String(style.underline).startsWith('double')?'double':'solid',
      color:displayColor(formatInk(style,sampleNumber,label)||style.color||'',style.bg||''),backgroundColor:style.bg||'var(--surface)',
      boxShadow:edgeShadow(style),textAlign:style.align||((n!=null||numberPage)?'right':'left'),
      alignItems:style.vertical==='top'?'flex-start':style.vertical==='bottom'?'flex-end':'center'
    });
    if(needsAlignment(style))paintAlignment(cell,span,style,{w:sampleBody.clientWidth||372,h:sampleBody.clientHeight||108},n!=null||numberPage);
    cellDecorations(cell,style);
    const caption=value===''?'Hidden by this format':n==null&&sampleNumber!=null?'Sample number':text?'Preview':'Sample text';
    previewNote.textContent=caption+' · '+(decimalFormat(style)||'General');
    previewNote.title=previewNote.textContent;
  }
  function submit(){
    if(changes.numFmt){
      try{worksheetNumber(changes.numFmt,123.456,false)}catch{showPage(0);throw Error('Check the number format.')}
    }else if(changes.format==='custom'){showPage(0);throw Error('Enter a format code.')}
    if(definition){
      const format=structuredClone(base);
      for(const [k,v] of Object.entries(changes)){
        if(v==null||v==='')delete format[k];else format[k]=v;
      }
      if(borders)applyBorderFields(format,borders,a.x,a.y,true);
      return definition.save(format);
    }
    applyCellFields(changes,borders);
  }
  ui.dialog.classList.add('cell-dialog');
  tabs.setAttribute('role','tablist');tabs.setAttribute('aria-label','Cell formatting');
  sampleBody.setAttribute('aria-live','polite');
  live.append(sampleBody);sample.append(group(address,previewNote),live);
  ui.content.append(tabs,sample,actions);
  const controls={base,page,update};
  numberFields(controls);alignmentFields(controls);fontFields(controls);
  borderFields(controls,command=>{borders=command;definition?.include({edges:true});preview()});fillFields(controls);
  const guard=page('Protection');
  const locked=checkBox('Locked',editor?base.locked!==false:lockSetting(current(),a.x,a.y,'locked')??true);
  const hide=checkBox('Hide formula',editor?!!base.hideFormula:lockSetting(current(),a.x,a.y,'hideFormula')||false);
  locked.el.disabled=hide.el.disabled=readonly;
  locked.el.onchange=()=>update({locked:locked.el.checked});
  hide.el.onchange=()=>update({hideFormula:hide.el.checked});
  guard.append(locked.row,hide.row,element('small','',readonly?'Unprotect this sheet to change these settings.':
    'These settings take effect when you protect the sheet. Unlock cells that people can edit.'));
  const selection=element('small','selection-summary',editor?editor.hint:selectedSummary());
  selection.title=editor?editor.hint:'Only changes you make here apply to the selected cells.';
  ui.footer.prepend(selection);
  showPage(active);ui.open(definition?.focus||parts[active].button);preview();
  const observer=new ResizeObserver(preview);observer.observe(sampleBody);
  ui.dialog.addEventListener('close',()=>observer.disconnect(),{once:true});
}
