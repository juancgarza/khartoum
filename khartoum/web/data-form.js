'use strict';
// Keep one typed field per heading. Screen readers get the heading as
// the accessible name and the address or rule as a separate description.
function formRecordControl(field,index,searching,initial){
  const wrap=element('div','df-field'),label=element('label','df-name');
  const name=field.name,id='df-input-'+index;
  const coordinate=searching?col(field.x):ref(field.x,field.row);
  const address=element('span','df-address',coordinate),box=element('div','df-input');
  label.htmlFor=id;label.append(address,element('span','',name));
  wrap.append(label,box);
  let input,extra='';
  if(!searching&&(field.computed||field.locked)){
    input=textInput(name,initial);input.readOnly=true;
    input.placeholder=field.computed?'Calculated on save':'Empty';
    extra=field.computed?'Calculated':'Read only';
    wrap.classList.add('df-locked');
    const mark=element('span','df-readonly',field.computed?'ƒx':'');
    if(!field.computed)mark.innerHTML=icon('Lock');
    mark.title=extra;mark.setAttribute('aria-hidden','true');box.append(mark);
  }else if(!searching&&field.checkbox){
    input=textInput(name,'','checkbox');input.checked=initial==='TRUE';
    box.classList.add('df-check');
    const status=element('label','',input.checked?'Yes':'No');status.htmlFor=id;
    input.onchange=()=>status.textContent=input.checked?'Yes':'No';
    box.append(status);
  }else{
    input=textInput(name,initial,initial.includes('\n')?'textarea':'text');
    input.maxLength=32767;input.spellcheck=false;
    input.placeholder=searching?'Any value':field.date?'YYYY-MM-DD':'';
    if(!searching&&field.choices?.length){
      const choices=element('datalist');choices.id=id+'-choices';
      for(const option of field.choices)choices.append(new Option(option,option));
      input.setAttribute('list',choices.id);box.append(choices);
    }
    if(!searching&&field.prompt)extra=field.prompt;
  }
  input.id=id;box.prepend(input);
  const hint=element('span','df-hint',extra);
  hint.id=id+'-hint';
  if(extra){box.append(hint);input.setAttribute('aria-describedby',hint.id)}
  return {wrap,input,initial,read:()=>input.type==='checkbox'?(input.checked?'TRUE':'FALSE'):input.value};
}

function dataForm(){
  const source=dataFormSource();
  const ui=panel('Data form','Save record'),{dialog,content,form,footer,ok,message}=ui;
  dialog.classList.add('data-form');
  const status=element('div','df-status'),title=element('strong','df-source');
  const meta=element('div','df-meta'),count=element('span','df-count');
  const navigation=element('div','df-navigation'),top=element('div','df-top');
  const list=element('div','df-list'),help=element('small','df-help');
  const live=element('small','df-live');live.setAttribute('role','status');
  count.setAttribute('aria-live','polite');
  const index=textInput('Record number','','number');index.min=1;index.step=1;
  const indexLabel=element('label','df-index');indexLabel.append('Record ',index,count);
  const blank=()=>source.headers.map(()=>'');
  let criteria=blank(),rows=formVisibleRecords(source),matches=rows,mode='record';
  let cursor=rows.includes(a.y)?a.y:rows.find(y=>y>=a.y)??rows.at(-1);
  let fields=[],controls=[],previewTimer,initialColumn=Math.max(0,a.x-source.l);
  const limited=()=>source.reason||sheetProtected(current());
  const reading=()=>mode==='record',adding=()=>mode==='new',searching=()=>mode==='criteria';
  const filtered=()=>criteria.some(Boolean);
  const values=()=>controls.map(control=>control.read());
  const modified=()=>!searching()&&controls.some(c=>!c.input.readOnly&&c.read()!==c.initial);
  const firstEditable=()=>controls.find(c=>!c.input.readOnly)?.input;
  const invoke=fn=>{
    message.textContent='';
    try{fn()}catch(error){message.textContent=error.message||String(error)}
  };
  const command=(label,fn,img='',cls='outline')=>action(label,()=>invoke(fn),cls,img);
  const prev=command('Find Prev',()=>move(-1),'ChevronLeft');
  const next=command('Find Next',()=>move(1),'ChevronRight');
  const search=command('Criteria',()=>{mode='criteria';draw(0)},'Search');
  const clear=command('Clear criteria',()=>{criteria=blank();refresh(cursor);mode='record';draw()},'X');
  const create=command('New',()=>{mode='new';draw()},'Plus');
  const restore=command('Restore',()=>draw(focusedColumn(),'Restored the saved values.'),'Undo2');
  const remove=command('Delete',askDelete,'Trash2','df-delete');
  const back=command('Back',()=>{
    const leave=()=>{mode='record';draw()};
    if(adding()&&modified())checkDiscard(leave);
    else leave();
  });
  const close=command('Close',requestClose);
  const exit=dialog.querySelector('button[aria-label="Close"]');
  exit.setAttribute('aria-label','Close data form');exit.onclick=requestClose;
  dialog.oncancel=e=>{e.preventDefault();requestClose()};
  function focusedColumn(){
    return Math.max(0,controls.findIndex(c=>c.input===document.activeElement));
  }
  function focusField(j){
    const field=controls[j]?.input;
    const target=field&&!field.readOnly?field:firstEditable()||field||(!create.disabled&&!create.hidden?create:close);
    target.focus();
    if(target.type==='text')target.select();
  }
  function refresh(preferred){
    rows=formVisibleRecords(source);
    matches=formMatchingRecords(source,rows,criteria);
    cursor=matches.includes(preferred)?preferred:matches.find(y=>y>=preferred)??matches.at(-1);
  }
  function move(delta){
    if(searching()){find(delta);return}
    if(adding()||modified()||!matches.length)return;
    const pos=matches.indexOf(cursor)+delta;
    if(pos<0||pos>=matches.length)return;
    cursor=matches[pos];draw(focusedColumn());
  }
  function jump(){
    if(index.disabled||!reading())return;
    const n=Number(index.value);
    if(!Number.isInteger(n)||n<1||n>matches.length){
      index.value=String(matches.indexOf(cursor)+1);
      throw Error('Enter a record number from 1 to '+matches.length+'.');
    }
    cursor=matches[n-1];draw();
  }
  function find(delta){
    const proposed=values();
    const found=formMatchingRecords(source,rows,proposed);
    if(!found.length)throw Error('No visible records match. Change a condition or clear the criteria.');
    criteria=proposed;matches=found;mode='record';
    cursor=delta===1?found[0]:found.at(-1);
    draw(0,found.length===1?'One matching record.':found.length+' matching records.');
  }
  function checkDiscard(leave){
    const d=panel('Discard changes?','Discard changes',leave);
    d.content.append(element('p','','Discard the unsaved values in this record?'));
    d.open(d.footer.querySelector('button'));
  }
  function requestClose(){
    if(modified())checkDiscard(()=>dialog.close());
    else dialog.close();
  }
  function askDelete(){
    if(!reading()||cursor==null||modified()||limited())return;
    const where=selectionAddress([source.l,cursor,source.r,cursor]);
    const d=panel('Delete this record?','Delete record',()=>{
      formDeleteRecord(source,cursor);refresh(cursor);
      draw(0,'Deleted '+where+'. Close the form to undo.');
      d.dialog.addEventListener('close',()=>focusField(0),{once:true});
    });
    d.content.append(element('p','','Delete '+where+' from '+(source.name||current().name)+'? Only the cells in this list will move up.'));
    d.open(d.footer.querySelector('button'));
  }
  function save(){
    if(searching()){find(1);return}
    if(ok.disabled)return;
    const addingNow=adding(),row=addingNow?source.last+1:cursor;
    formWriteRecord(source,row,fields,values(),addingNow);
    refresh(row);
    const result=rows.includes(row)?matches.includes(row)?'':' This record no longer matches the criteria.':' A worksheet filter hides this record.';
    if(!addingNow)mode='record';
    draw(0,(addingNow?'Added':'Saved')+' row '+(row+1)+'.'+result);
  }
  function sync(){
    const changed=modified(),pos=matches.indexOf(cursor),canMove=reading()&&!changed;
    const hidden=source.size-rows.length;
    prev.disabled=!searching()&&(!canMove||pos<=0);
    next.disabled=!searching()&&(!canMove||pos<0||pos+1>=matches.length);
    index.disabled=!canMove||!matches.length;
    search.disabled=changed||!rows.length;create.disabled=changed||!!limited();
    remove.disabled=changed||cursor==null||!!limited();
    restore.disabled=!changed;
    clear.disabled=changed;
    ok.disabled=!searching()&&!changed;
    const label=searching()?'Search criteria':adding()?'New record':cursor==null?'No record':'Row '+(cursor+1);
    meta.textContent=[label,filtered()&&!searching()?'Filtered':'',hidden?hidden+' hidden':'',changed?'Unsaved':''].filter(Boolean).join(' · ');
    dialog.classList.toggle('df-modified',changed);
  }
  function preview(){
    clearTimeout(previewTimer);
    if(searching()||!fields.some(f=>f.computed))return;
    const editing=modified();
    if(!editing){
      for(const [j,f] of fields.entries())if(f.computed)controls[j].input.value=f.value;
      return;
    }
    live.textContent='Calculating preview…';
    previewTimer=setTimeout(()=>{
      if(!dialog.open)return;
      try{
        const result=formDraftResults(source,fields,values(),adding());
        for(const [j,f] of fields.entries())if(f.computed)controls[j].input.value=result[j];
        live.textContent='Calculated fields show a preview.';
      }catch{
        for(const [j,f] of fields.entries())if(f.computed)controls[j].input.value='';
        live.textContent='Calculated fields will update after saving.';
      }
    },180);
  }
  function draw(column=0,note=''){
    clearTimeout(previewTimer);
    message.textContent='';live.textContent=note;
    const query=searching(),pending=adding(),present=!reading()||cursor!=null;
    title.textContent=source.name||current().name;
    title.title=title.textContent;
    status.textContent=selectionAddress(source.range);
    indexLabel.hidden=!reading();index.max=Math.max(1,matches.length);
    index.value=cursor==null?'':String(matches.indexOf(cursor)+1);
    count.textContent=' of '+matches.length.toLocaleString('en-US');
    search.hidden=!reading();create.hidden=!reading()||!!limited();clear.hidden=pending||(!query&&!filtered());
    prev.hidden=next.hidden=pending;
    remove.hidden=!reading()||!!limited()||cursor==null;
    restore.hidden=query||!present;back.hidden=reading();close.hidden=!reading();
    ok.hidden=!present||query;ok.textContent=pending?'Add record':'Save record';
    list.replaceChildren();controls=[];fields=[];
    if(present){
      const row=pending?source.last+1:cursor;
      fields=query?source.headers.map((name,j)=>({name,x:j+source.l})):formRecordFields(source,row,pending);
      for(const [j,field] of fields.entries()){
        const c=formRecordControl(field,j,query,query?criteria[j]:field.value);
        controls.push(c);list.append(c.wrap);
      }
      if(reading()&&!firstEditable())ok.hidden=restore.hidden=true;
    }else{
      const empty=element('div','df-empty',!source.size?'This list has no records.':!rows.length?
        'All records are hidden by the worksheet.':'No records match these criteria.');
      list.append(empty);
    }
    help.textContent=query?'Use a prefix, a comparison like >=10, or wildcards * and ?. All filled fields must match.':
      source.reason||(pending?'Enter adds a record. The next form opens blank.':
      !present?'':sheetProtected(current())?'Only unlocked cells can be edited.':'Enter saves · Page Up / Page Down moves between records');
    dialog.dataset.mode=mode;
    list.scrollTop=0;sync();
    if(dialog.open)focusField(column);
  }
  navigation.append(prev,indexLabel,next);
  const summary=element('div','df-title');summary.append(title,status);
  const tools=element('div','df-tools');tools.append(search,clear,create);
  top.append(summary,tools);
  const sub=element('div','df-sub');sub.append(meta,navigation);
  content.append(top,sub,list,help,live);
  footer.replaceChildren(remove,restore,element('div','grow'),back,close,ok);
  form.noValidate=true;
  form.onsubmit=e=>{e.preventDefault();invoke(save)};
  list.addEventListener('input',()=>{
    message.textContent='';live.textContent='';sync();preview();
  });
  index.onchange=()=>{
    if(+index.value!==matches.indexOf(cursor)+1)invoke(jump);
  };
  dialog.addEventListener('keydown',e=>{
    if(e.isComposing||e.defaultPrevented)return;
    if(e.key==='Escape'&&!reading()){
      e.preventDefault();e.stopPropagation();invoke(()=>back.click());return;
    }
    if(e.key==='PageUp'||e.key==='PageDown'){
      e.preventDefault();e.stopPropagation();invoke(()=>move(e.key==='PageUp'?-1:1));return;
    }
    if(e.key==='Enter'&&e.target.tagName!=='BUTTON'&&(e.target.tagName!=='TEXTAREA'||e.ctrlKey||e.metaKey)){
      e.preventDefault();e.stopPropagation();invoke(e.target===index?jump:save);
    }
  });
  dialog.addEventListener('close',()=>{
    clearTimeout(previewTimer);
    if(cursor!=null&&selectableCell(current(),source.l,cursor)){
      selectRect([source.l,cursor,source.l,cursor],true);
    }
  });
  try{
    if(!rows.length&&!limited())mode='new';
    draw(initialColumn);
    guardedFocus(()=>{ui.open();focusField(initialColumn)});
  }catch(e){dialog.remove();throw e}
}
