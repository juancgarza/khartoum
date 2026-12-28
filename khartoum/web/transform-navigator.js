"use strict";
function filePreview(frame){
  const {rows,cols}=transformShape(frame);
  const host=element('div','query-grid file-sample'),table=element('table');
  table.setAttribute('aria-label','File preview');
  const head=table.createTHead().insertRow(),body=table.createTBody();
  for(const name of frame.columns)head.append(element('th','',name));
  for(let y=0;y<Math.min(rows,6);y++){
    const row=body.insertRow();
    for(let x=0;x<cols;x++){
      const raw=frame.cells[y*cols+x],cell=row.insertCell();
      const text=raw?transformText(raw):'null';
      cell.textContent=text.length>100?text.slice(0,99)+'…':text;
      cell.className='query-'+(raw[0]||'null');
    }
  }
  host.tabIndex=0;host.setAttribute('aria-label','First six rows');host.append(table);
  return host;
}
function fileReports(reports){
  const log=element('div','file-import-log');
  log.tabIndex=0;log.setAttribute('aria-label','File results');
  for(const r of reports.slice().sort((a,b)=>Number(!!b.error)-Number(!!a.error))){
    const row=element('div',r.error?'rejected':'');
    const reason=r.error||r.rows.toLocaleString()+' rows'+(r.hidden?' · Includes hidden data':'')+
      (r.pending?' · Recalculated':'');
    row.append(element('span','',r.name),element('span','',reason));
    log.append(row);
  }
  return log;
}
// A preview is a transaction. Closing the dialog, changing the selector
// or selecting another file discards the in-flight result.
function fileNavigator(ui,body,mode,prior){
  const multi=mode==='combine',defaults=prior?.pick;
  const file=textInput(multi?'Choose files':'Choose workbook','','file');
  file.multiple=multi;
  const choose=selectInput('Pick from',['Files','Folder'],'Files');
  const options=element('div','query-options'),details=element('div','query-options');
  const status=element('small','file-import-status');status.setAttribute('role','status');
  const preview=element('div','query-options');
  const header=checkBox('Use first row as headers',defaults?.header!==false);
  const origin=checkBox('Include source filename',defaults?.origin??multi);
  const skip=checkBox('Skip files with errors',!!defaults?.skip);
  const union=checkBox('Allow different columns',!!defaults?.union);
  const area=textInput('Worksheet range',defaults?.area||'');area.maxLength=64;area.placeholder='Entire sheet';
  const sep=selectInput('Separator',[['','By extension'],[',','Comma'],[';','Semicolon'],['\t','Tab'],['|','Pipe']],defaults?.sep||'');
  const batch=group(origin.row,union.row,skip.row);batch.classList.add('file-flags');
  const accepted=workbookPicker+(multi?',.csv,.tsv,.txt,.json':'');
  let selected,files=[],format,items,object,sample,controller,timer,locked=false;
  function cancel(){
    clearTimeout(timer);controller?.abort();controller=null;
  }
  function start(note){
    cancel();selected=null;
    preview.replaceChildren();status.textContent=note;ui.ok.disabled=true;ui.message.textContent='';
    controller=new AbortController();
    return controller.signal;
  }
  function problem(error,signal){
    if(signal?.aborted)return;
    status.textContent='';ui.message.textContent=error.message||String(error);ui.ok.disabled=true;
  }
  async function combine(signal){
    if(signal.aborted)return;
    try{
      const pick={mode,format,header:header.el.checked,sep:sep.value,origin:multi&&origin.el.checked,
        skip:multi&&skip.el.checked,union:multi&&union.el.checked};
      if(format==='book'){
        const item=items[object.selectedIndex];
        if(!item)throw Error('Choose an available table, worksheet or name.');
        Object.assign(pick,{object:item.object,item:item.item,scope:item.scope,
          area:item.object==='sheet'?area.value.trim().toUpperCase():''});
      }
      const {source,reports}=await combineQueryFiles(files,pick,sample,signal,(i,name)=>{
        status.textContent='Reading '+(i+1)+' of '+files.length+' · '+name;
      });
      if(signal.aborted)return;
      const errors=reports.filter(r=>r.error).length;
      preview.replaceChildren(fileReports(reports));
      if(!source)throw Error(errors===files.length?'No matching files. Check the selection.':'Review the files below or select “Skip files with errors”.');
      const {rows,cols}=transformShape(source.frame);
      status.textContent=(files.length-errors)+' of '+files.length+' files · '+rows.toLocaleString()+
        ' rows · '+cols+' columns'+(errors?' · '+errors+' skipped':'');
      preview.append(filePreview(source.frame));
      selected=source;ui.ok.disabled=false;
    }catch(e){problem(e,signal)}
  }
  function refresh(event){
    if(locked||!files.length||format==='book'&&!object)return;
    const signal=start('Building preview…');
    if(event?.target===area)timer=setTimeout(()=>combine(signal),240);
    else combine(signal);
  }
  function showObject(){
    const item=items[object.selectedIndex];
    header.row.hidden=!item||item.object==='table';
    area.parentElement.hidden=item?.object!=='sheet';
    const range=details.querySelector('.file-dimensions');
    range.textContent=item?selectionAddress(item.range):'';
  }
  async function openSample(index){
    const signal=start('Reading sample workbook…');
    details.replaceChildren();sample=object=items=null;locked=true;
    try{
      const ref=files[index];
      const opened=await openLinkFile(ref,signal);
      if(signal.aborted)return;
      items=workbookObjects(opened);
      if(!items.length)throw Error('This sample has no visible worksheets.');
      sample={file:ref,opened,items};
      const match=defaults?.format==='book'?pickedObject(items,defaults):items[0];
      object=selectInput('Workbook item',items.map((item,i)=>[i,item.label]),items.indexOf(match));
      if(!match)object.selectedIndex=-1;
      const dimensions=element('small','file-dimensions');
      const range=labelled('Optional range',[area]);
      const fields=group(labelled('Navigator',[object]),range);
      fields.classList.add('file-items');
      details.append(fields,group(dimensions,header.row));
      showObject();
      object.onchange=()=>{area.value='';showObject();refresh()};
      locked=false;
      if(!match)throw Error('The previous item is missing. Choose a replacement.');
      refresh();
    }catch(e){problem(e,signal)}
  }
  function selectGroup(group,kind){
    start('Reading sample…');details.replaceChildren();
    files=group;format=kind;object=items=sample=null;locked=true;
    options.querySelector('.file-example')?.remove();
    try{
      checkFileBatch(files);
      if(kind==='book'){
        if(files.length>1){
          const list=selectInput('Sample workbook',files.map((f,i)=>[i,f.name]),0);
          const row=labelled('Sample workbook',[list]);row.classList.add('file-example');options.append(row);
          list.onchange=()=>openSample(+list.value);
        }
        openSample(0);
      }else{
        if(kind==='csv')details.append(labelled('Separator',[sep]));
        locked=false;refresh();
      }
    }catch(e){problem(e)}
  }
  function scan(){
    const list=Array.from(file.files);
    cancel();locked=true;files=[];sample=object=items=null;
    options.replaceChildren();details.replaceChildren();preview.replaceChildren();
    selected=list.length?null:prior;
    status.textContent=selected?'Current snapshot · '+prior.name:'';
    ui.message.textContent='';ui.ok.disabled=!selected;
    batch.hidden=true;
    if(!list.length)return;
    const groups=importFileGroups(list,file.webkitdirectory);
    if(!multi)for(const key of groups.keys())if(key!=='book')groups.delete(key);
    if(!groups.size)return problem(Error(multi?'Choose workbook, CSV, TSV, text or JSON files.':'Choose a supported workbook.'));
    const labels={book:'Workbooks',csv:'Delimited text',json:'JSON records'};
    const first=groups.has(defaults?.format)?defaults.format:groups.keys().next().value;
    const groupType=selectInput('Files to include',Array.from(groups,([key,group])=>[key,labels[key]+' · '+group.length]),first);
    const summary=element('small');
    if(multi){
      batch.hidden=false;
      if(groups.size>1)options.append(labelled('Files to include',[groupType]));
      options.append(summary);
    }
    groupType.onchange=()=>{
      const selected=groups.get(groupType.value),ignored=list.length-selected.length;
      summary.textContent=ignored?ignored+' other files excluded from this selection.':'';
      summary.hidden=!ignored;selectGroup(selected,groupType.value);
    };
    groupType.onchange();
  }
  choose.onchange=()=>{
    file.value='';const folder=choose.value==='Folder';
    file.toggleAttribute('webkitdirectory',folder);
    file.setAttribute('aria-label',folder?'Choose folder':'Choose files');
    file.accept=folder?'':accepted;
    scan();
  };
  for(const input of [sep,header.el,origin.el,skip.el,union.el])input.onchange=refresh;
  area.oninput=refresh;
  file.accept=accepted;file.onchange=scan;
  if(multi&&'webkitdirectory' in file)body.append(group(labelled('Pick from',[choose]),labelled('Up to 32 files',[file])));
  else body.append(file);
  const help=multi?'Match by column name. Folder selection includes subfolders. ':
    'Select a table, name or worksheet. The source is recalculated locally. ';
  body.append(element('small','',help+'Choose new files to replace the saved snapshot.'),
    options,details,batch,status,preview);
  scan();
  return {
    read(){if(!selected)throw Error('Wait for a valid preview.');return selected},
    close:cancel
  };
}
