'use strict';
function navigationObject(entry){
  const {tab,kind,i,index,object,origin}=entry;
  if(book.sheets[i]!==tab||kind==='pivot'&&model.pivots[i]?.[index]!==object||
    origin&&origin!=='budget'&&tab[origin]?.[index]!==object)
    throw Error('This item has changed. Select it again in Navigation.');
  return object;
}
function visitNavigation(entry){
  const {tab,i,kind,index,range,ranges}=entry;
  const obj=navigationObject(entry);
  if(entry.hidden){
    const sheet=kind==='sheet',verb=sheet?'Unhide':'Show',label=navigationKinds[kind][0].toLowerCase();
    const ui=panel(verb+' '+label,verb,()=>{
      revealNavigation(entry);
      visitNavigation({...entry,hidden:false});
    });
    ui.content.append(element('p','',verb+' “'+entry.label+'” in this workbook?'));
    ui.open(ui.ok);return;
  }
  if(book.index!==i)switchTo(i);
  if(kind==='sheet'||tab.chartSheet){focusGrid();return}
  if(ranges||range){
    const addresses=(ranges||[range]).map(selectionAddress);
    if(addresses.length>1)goToAreas(addresses);
    else goTo(addresses[0]);
    focusGrid();return;
  }
  if(entry.origin==='budget'){
    const panel=$('charts').querySelectorAll('.budget-charts>.chart')[index];
    if(!panel)throw Error('Clear the filter to see the budget charts.');
    panel.parentElement.classList.remove('cell-under');
    panel.tabIndex=-1;panel.setAttribute('aria-label',entry.label);
    panel.focus({preventScroll:true});panel.scrollIntoView({block:'nearest',inline:'nearest'});return;
  }
  if(gridState.x.hidden(obj.x)||gridState.y.hidden(obj.y))throw Error('The anchor is hidden. Clear the filter or unhide that row or column.');
  if(kind==='plot'){focusPlot(index);return}
  if(kind==='drawing'){focusPicture(index);return}
  revealCell(obj.x,obj.y,true);
  focusDrawingElement($('charts').querySelector('[data-'+kind+'="'+index+'"]'));
}
function revealNavigation(entry){
  const obj=navigationObject(entry);
  if(entry.kind==='sheet'){
    if(book.structure?.lockStructure)throw Error('Unprotect the workbook structure to unhide sheets.');
    change(()=>delete entry.tab.hidden,true);
  }else{
    requireAction(entry.tab,'objects');
    change(()=>{
      if(entry.kind==='plot'&&entry.tab.hidePlots)delete entry.tab.hidePlots;
      delete obj.hidden;
    },true);
  }
}
function navigationRename(entry){
  const obj=navigationObject(entry),report=entry.kind==='pivot',tab=entry.tab;
  requireAction(tab,report?'pivotTables':'objects');
  const noun=navigationKinds[entry.kind][0];
  const ui=panel('Rename '+(report?noun:noun.toLowerCase()),'Rename',()=>{
    navigationObject(entry);
    const next=field.value.trim();
    if(report){
      checkPivotTitle(next,obj);
      if(next===obj.name)return;
      const target=obj.live?tab.pivot:obj;
      change(()=>{
        updatePivotLinks(tab,obj.name,next);
        target.name=next;
      });
    }else{
      if(!validDrawingIdentity({objectName:next}))throw Error('Enter a name of up to 255 characters.');
      if(worksheetDrawingNames(tab,obj).has(next.toLowerCase()))
        throw Error('Another object on this sheet already uses that name.');
      change(()=>obj.objectName=next,true);
    }
  });
  const field=textInput('Name',entry.label);field.maxLength=255;
  ui.content.append(labelled('Name',[field]));
  if(!report)ui.content.append(element('p','',entry.kind==='plot'?'The chart title will stay the same.':'The picture description will stay the same.'));
  ui.open(field);
}
function navigationRemove(entry){
  const label=navigationKinds[entry.kind][0].toLowerCase();
  const ui=panel('Delete '+label,'Delete',()=>{
    navigationObject(entry);requireAction(entry.tab,'objects');
    change(()=>entry.tab[entry.origin].splice(entry.index,1),true);
  });
  ui.content.append(element('p','','Delete “'+entry.label+'” from '+entry.tab.name+'?'));
  ui.open(ui.footer.querySelector('button'));
}
function navigationActions(entry){
  const {kind,tab}=entry;
  if(kind==='sheet')return entry.hidden?[['Unhide sheet',()=>visitNavigation(entry),'Eye']]:[];
  if(kind==='pivot')return [['Rename…',()=>navigationRename(entry),'Pencil']];
  const drawing=['plots','drawings'].includes(entry.origin);
  if(!drawing&&kind!=='shape')return [];
  const actions=[];
  if(drawing)actions.push(['Rename…',()=>navigationRename(entry),'Pencil']);
  if(!tab.chartSheet){
    if(entry.hidden)actions.push(['Show',()=>revealNavigation(entry),'Eye']);
    else actions.push(['Hide',()=>{
      const obj=navigationObject(entry);requireAction(tab,'objects');
      change(()=>obj.hidden=true,true);
    },'EyeOff']);
    if(drawing)actions.push(['Delete…',()=>navigationRemove(entry),'Trash2']);
  }
  return actions;
}
function navigationMenu(entry,el,tree){
  const options=navigationActions(entry);
  if(!options.length)return;
  popup(el,options);
  const items=[...menu.querySelectorAll('button')];
  items.forEach((button,i)=>button.onkeydown=e=>{
    const pos={ArrowUp:(i+items.length-1)%items.length,ArrowDown:(i+1)%items.length,Home:0,End:items.length-1}[e.key];
    if(pos!=null){e.preventDefault();items[pos].focus()}
    else if(e.key==='Escape'||e.key==='Tab'){
      e.preventDefault();menu.hidden=true;tree.focus({preventScroll:true});
    }
  });
  items[0].focus({preventScroll:true});
}
