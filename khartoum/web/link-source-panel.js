"use strict";
function linkedAreaLabel(areas){
  const labels=areas.slice(0,3).map(selectionAddress);
  if(areas.length>3)labels.push('+'+(areas.length-3)+' more');
  return labels.join(', ');
}
function workbookSourceActions(ui){
  const sheets=book.sheets.filter(s=>s.workbookSource);
  const open=(target=null)=>{ui.dialog.close();fileLinkPanel(null,target)};
  const add=action('New link…',()=>open(),'outline','FileSpreadsheet');
  const top=group(element('strong','','Linked copies'),element('div','grow'),add);
  ui.content.append(top);
  if(!sheets.length){
    ui.content.append(element('p','','Choose a workbook and copy a range or table to a new sheet. You can refresh its values later with an updated file.'));
    return add;
  }
  const list=element('div','file-links');
  for(const s of sheets){
    const source=s.workbookSource,box=element('div','linked-copy');
    const jump=action('Open sheet',()=>{
      ui.dialog.close();switchTo(book.sheets.indexOf(s));
      const [x,y]=source.areas[0];select(x,y);
    });
    jump.disabled=!!s.hidden;
    const end=action('Break link…',()=>{
      const p=panel('Break workbook link','Break link',()=>{
        if(s.workbookSource!==source||!book.sheets.includes(s))throw Error('The linked sheet changed. Open Workbook links again.');
        requireUnprotected(s);change(()=>{delete s.workbookSource},true);ui.dialog.close();
        notice('Kept the values in '+s.name+' · Undo to restore the link');
      });
      p.content.append(element('p','','Keep the values on “'+s.name+'” and remove the refresh settings. Formulas that use the local sheet will keep working.'));
      p.open();
    });
    const refresh=action('Refresh…',()=>open(s),'outline','RefreshCw');
    box.append(element('strong','',s.name),element('small','',source.sheet+' · '+
      (source.table?'Table '+source.table:linkedAreaLabel(originalLinkAreas(source)))),group(refresh,jump,end));
    list.append(box);
  }
  ui.content.append(list,element('small','','Refresh lets you choose a new version or change the source. Files are never read automatically.'));
  return list.querySelector('button');
}
function fileLinkPreview(d){
  const host=element('div','file-link-preview');
  const {samples,diff,target,cells,local,link,hidden,dates,errors,edited,source}=d;
  const metrics=element('div','file-link-totals');
  const count=(label,n)=>{
    const item=element('div');
    item.append(element('small','',label),element('strong','',n.toLocaleString('en-US')));
    metrics.append(item);
  };
  if(target){
    count('Added',diff.added);count('Updated',diff.changed);count('Cleared',diff.removed);
  }else{
    count('Values',cells.size);count('Hidden',hidden);
    if(link)count('References',link.entries.length);else count('Errors',errors);
  }
  host.append(metrics);
  if(samples.length){
    const table=element('table'),head=table.createTHead().insertRow(),body=table.createTBody();
    table.setAttribute('aria-label','Preview linked values');
    for(const title of ['Cell',...target?['Current']:[],'From file'])head.append(element('th','',title));
    for(const [addr,from,to] of samples){
      const row=body.insertRow();
      for(const v of [addr,...target?[from]:[],to]){
        const td=row.insertCell();
        td.textContent=v==null?'Blank':v.startsWith("'")?v.slice(1,140):v.slice(0,140);
        if(v==null)td.className='link-blank';
      }
    }
    host.append(table);
  }else if(target)host.append(element('small','','The source and the local values agree.'));
  const detail=element('small');
  detail.textContent=local?'Linked table · '+local.name+' · '+selectionAddress(local.range):(d.settings.offset?'Source · '+linkedAreaLabel(originalLinkAreas(d.settings))+' → ':'Cells · ')+linkedAreaLabel(d.settings.areas);
  host.append(detail);
  if(d.settings.areas.length>3){
    const areas=element('details');
    areas.append(element('summary','','Review all source ranges'),element('small','',d.settings.areas.map(selectionAddress).join(', ')));
    host.append(areas);
  }
  const caution=[];
  if(edited)caution.push('The local values may have been edited. Refresh replaces the linked cells.');
  if(!cells.size)caution.push('The selected source is empty. Refresh will clear the linked values.');
  if(hidden)caution.push(hidden.toLocaleString('en-US')+' values are hidden or filtered in the source.');
  if(errors)caution.push(errors.toLocaleString('en-US')+' error values will be copied.');
  if(caution.length)host.append(element('small','link-warning',caution.join(' ')));
  if(dates)host.append(element('small','',dates+' calendar values adjusted for the date system.'));
  if(source.pending)host.append(element('small','','This preview recalculated pending source formulas.'));
  if(source.source.importWarnings?.length)host.append(element('small','','Some source features could not be loaded. Verify the preview.'));
  return host;
}
function fileLinkPanel(link=null,target=null){
  const owner=book,original=target?.workbookSource;
  const file=element('input');file.type='file';file.accept=officeXMLPicker+',.xlsb,.xls,.xlt,.xml,.ods,.ots,.fods,.khartoum,.html';
  file.setAttribute('aria-label','Source file');
  const item=selectInput('Source sheet or table',[]),address=textInput('Source range');
  const range=labelled('Source range',[address]),name=textInput('Local sheet name',target?.name||'');
  const controls=element('div','file-link-controls'),preview=element('div'),summary=element('small');
  const accept=checkBox('I reviewed these values and want to continue');
  const label=target?'Refresh workbook link':link?'Reconnect from file':'New workbook link';
  const command=target?'Refresh values':link?'Import and reconnect':'Create link';
  let parsed,items=[],draft,revision=0;
  const p=panel(label,command,()=>{
    if(!draft||owner!==book||target&&target.workbookSource!==original)throw Error('Preview this workbook again.');
    commitFileLink(draft,name.value.trim(),accept.el.checked);
  });
  p.dialog.classList.add('file-link-dialog');
  p.ok.disabled=true;
  const currentDraft=()=>items[+item.value];
  function ready(){
    p.ok.disabled=!draft||!target&&!name.value.trim()||!accept.row.hidden&&!accept.el.checked;
  }
  function reset(){
    p.ok.disabled=accept.row.hidden=true;accept.el.checked=false;
    p.message.textContent='';preview.replaceChildren();draft=null;
    return ++revision;
  }
  async function update(){
    const token=reset(),selected=currentDraft();
    if(!selected)return;
    try{
      const areas=selected.table?null:original?originalLinkAreas(original):link?linkCoordinates(link):[rangeOf(address.value)];
      const result=await prepareFileLink(fileLinkDraft(parsed,selected,areas,link,target));
      if(revision!==token||!p.dialog.open)return;
      draft=result;
      preview.replaceChildren(fileLinkPreview(draft));
      accept.row.hidden=!(draft.hidden||draft.errors||draft.edited||!draft.cells.size);
      ready();
    }catch(e){if(revision===token)p.message.textContent=e.message}
  }
  function selectSource(){
    const picked=currentDraft();
    range.hidden=!!(target||link||!picked||picked.table);
    if(picked&&!target)name.value=uniqueName('Linked '+(picked.table?.name||picked.s.name));
    if(!range.hidden){
      let x=0,y=0;
      for(const id of parsed.computed.results[picked.i].cells.keys()){
        x=Math.max(x,id%maxCols);y=Math.max(y,Math.floor(id/maxCols));
      }
      address.value=selectionAddress([0,0,x,y]);
    }
    update();
  }
  file.onchange=async()=>{
    const token=reset(),f=file.files[0];
    parsed=null;items=[];item.replaceChildren();controls.hidden=true;summary.textContent='';
    if(!f)return;
    try{
      summary.textContent='Reading and recalculating the source…';
      const candidate=await openLinkFile(f);
      if(token!==revision||!p.dialog.open)return;
      parsed=candidate;
      const kind=link?.type||(target?original.table?'table':'sheet':'');
      items=parsed.items.filter(v=>!kind||!!v.table===(kind==='table'));
      if(!items.length)throw Error('No compatible '+kind+' is available in this file.');
      const wanted=link?.name||original?.table||original?.sheet;
      const index=wanted?items.findIndex(v=>(v.table?.name||v.s.name).toUpperCase()===wanted.toUpperCase()):
        items.findIndex(v=>v.i===parsed.source.index&&!v.table);
      if(wanted&&index<0)item.add(new Option('Select a replacement…','-1'));
      for(const [i,v] of items.entries())item.add(new Option((v.table?'Table · '+v.table.name+' · ':'Sheet · ')+v.s.name+
        (v.s.hidden?' · hidden':''),String(i)));
      item.value=String(wanted?index:Math.max(0,index));
      summary.textContent='';
      controls.hidden=false;selectSource();
    }catch(e){if(token===revision){summary.textContent='';p.message.textContent=e.message}}
  };
  item.onchange=selectSource;address.oninput=update;name.oninput=ready;accept.el.onchange=ready;
  controls.hidden=accept.row.hidden=true;
  controls.append(labelled('Source sheet or table',[item]),range);
  if(!target)controls.append(labelled('Local sheet name',[name]));
  if(link)p.content.append(element('strong','',link.id+(link.type==='table'?'!':'')+link.name+' · '+link.entries.length+' references'));
  if(target)p.content.append(element('strong','',target.name+' · '+linkedAreaLabel(original.areas)));
  p.content.append(element('p','','Choose a file from your device. Only selected results are copied. Formulas, macros and file paths stay out of the linked copy.'),
    labelled('Source file',[file]),summary,controls,preview,accept.row);
  p.dialog.addEventListener('close',()=>{revision++;parsed=null;draft=null;items=[];file.value=''});
  p.open();
}
