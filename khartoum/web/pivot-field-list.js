"use strict";
// The pane owns a proposed specification. The only path that can change
// a worksheet goes through the same builder and transaction as Refresh.
let pivotFieldPane=null;
function pivotFieldsPanel(prior=selectedPivot()){
  if(prior?.filterOnly)return pivotFilterPanel(prior);
  if(innerWidth<=1020)explanationPane?.detach();
  if(navigationPane&&innerWidth<=1020)navigationPane.detach(true);
  if(prior&&pivotFieldPane?.isOpen(prior))return pivotFieldPane.focus();
  const table=prior?null:tableAt();
  const origin=prior?.source||{sheet:current().name,table:table?.name,range:table?.range||analysisArea()};
  let source=pivotSource({source:origin});
  const [l,t,r,d]=source.range;
  if(t===d)throw Error('Choose the column headings and at least one data row.');
  if(l===r&&!prior)return pivotFilterPanel(null,origin);
  pivotFieldPane?.detach();
  const bookId=book._id;
  let sheetName=current().name,committing=false,dirty=false,az=false,dragged,proposal;
  const pane=element('aside'),body=$('sheetBody');
  pane.id='pivotFieldList';pane.setAttribute('aria-label','PivotTable Fields');
  const title=element('h2','','PivotTable Fields'),summary=element('small','pfl-source');
  const close=button('Close PivotTable Fields','X',()=>detach(true));
  const advanced=button('Edit pivot table','Settings2',()=>pivotPanel(prior));
  const fields=element('div','pfl-list'),search=textInput('Search fields','','search');
  const sort=button('Sort fields alphabetically','SortAsc',()=>{az=!az;drawFields();sort.focus()});
  const forms=selectInput('Report layout',reportForms),totals=checkBox('Subtotals');
  const areas=element('div','pfl-areas'),scroll=element('div','pfl-body');
  const defer=checkBox('Defer layout update'),apply=action('Update',commit,'primary');
  const reset=button('Discard field changes','RotateCcw',()=>{resetDraft();paint();search.focus()});
  const status=element('small','pfl-status');
  status.setAttribute('role','status');
  const toolbar=group(title,element('div','grow'),advanced,close);
  const controls=group(defer.row,element('div','grow'),reset,apply);
  const bar=group(search,sort);
  fields.setAttribute('role','group');fields.setAttribute('aria-label','Source fields');
  const board=element('div','pfl-board');
  board.append(element('small','','Drag fields between areas or use their menus.'),areas,group(forms,totals.row));
  const chooser=element('div','pfl-chooser');chooser.append(bar,fields);
  scroll.append(chooser,board);
  const bottom=element('div','pfl-apply');bottom.append(status,controls);
  pane.append(toolbar,summary,scroll,bottom);
  const zones=new Map(),kinds=new Map();
  for(const [key,label,img] of pivotZones){
    const wrap=element('div','pfl-region'),zone=element('div','pfl-zone');
    zone.setAttribute('role','group');zone.setAttribute('aria-label',label);
    const name=element('span','pfl-label',label);name.prepend(iconSpan(img));
    wrap.append(name,zone);zones.set(key,zone);areas.append(wrap);
    dropTarget(zone,key);
  }
  dropTarget(fields,null);
  function resetDraft(){
    proposal=prior?pivotOptions(prior):{
      source:origin,name:nextPivotName(),rowFields:[],colFields:[],pageFields:[],pages:[],values:[],
      groups:[],calculated:[],collapsed:[],sorts:[],fieldFilters:[],repeatFields:[],
      reportLayout:'compact',totals:true,rowTotals:true,columnTotals:true,
      subtotals:true,subtotalTop:true,expand:!table&&d===usedBounds(source.s).y
    };
    if(!prior)defer.el.checked=true;
    dirty=false;
  }
  function detach(redraw=false){
    if(!menu.hidden)menu.hidden=true;
    pane.remove();body.classList.remove('fields-open');pivotFieldPane=null;
    if(redraw){layout();highlight();focusGrid()}
  }
  function sync(){
    if(committing)return;
    if(bookId!==book._id||sheetName!==current().name||current().chartSheet)return detach();
    if(prior){
      const next=model.pivots[book.index]?.find(v=>v.name===prior.name);
      if(!next||next.filterOnly)return detach();
      if(next===prior)return;
      prior=next;
    }
    try{source=pivotSource({source:prior?.source||origin})}catch{return detach()}
    kinds.clear();
    if(prior)resetDraft();
    paint();
  }
  function say(message,error=false){
    status.classList.toggle('fault',error);
    status.setAttribute('title',message);
    status.textContent=message;
  }
  function commit(){
    committing=true;
    try{
      const first=!prior;
      const layout=buildPivotLayout(proposal,prior);
      putPivot(layout,prior,true);
      sheetName=current().name;
      prior=model.pivots[book.index].find(v=>v.name===proposal.name);
      if(first)defer.el.checked=false;
      source=pivotSource(prior);
      resetDraft();paint();
      say(layout.groups.toLocaleString('en-US')+' source rows · '+selectionAddress(prior.range));
      highlight();
      if(first)search.focus({preventScroll:true});
      return true;
    }catch(e){
      // A failed write may have restored a cloned snapshot.
      if(prior)prior=model.pivots[book.index]?.find(v=>v.name===prior.name)||prior;
      paint();say(e.message,true);return false;
    }finally{committing=false}
  }
  function modify(edit){
    try{
      const next=structuredClone(proposal);
      edit(next);
      proposal=next;dirty=true;
    }catch(e){paint();say(e.message,true);return}
    if(prior&&!defer.el.checked&&proposal.values.length)commit();
    else paint();
  }
  function fieldKind(field){
    if(proposal.calculated.some(f=>f.name===field))return 'number';
    if(proposal.groups.some(f=>f.name===field))return 'text';
    if(!kinds.has(field))kinds.set(field,pivotFieldKind(source,field));
    return kinds.get(field);
  }
  function move(item,dest,at){
    let spot;
    modify(next=>{
      const kind=dest==='values'&&item.zone!=='values'?fieldKind(item.field):null;
      spot=pivotMoveField(next,item,dest,at,kind);
    });
    const target=zones.get(dest)?.children[spot]||[...fields.querySelectorAll('input')].find(el=>el.getAttribute('aria-label')===item.field);
    (target||search).focus({preventScroll:true});
    target?.scrollIntoView({block:'nearest',inline:'nearest'});
  }
  function dragSource(el,item){
    el.draggable=true;
    el.ondragstart=e=>{
      dragged=item;
      e.dataTransfer.setData('application/x-khartoum-field','move');
      e.dataTransfer.effectAllowed='move';
      pane.classList.add('pfl-dragging');
    };
    el.ondragend=clearDrag;
  }
  function clearDrag(){
    dragged=null;pane.classList.remove('pfl-dragging');
    pane.querySelectorAll('.pfl-hover,.pfl-before').forEach(el=>el.classList.remove('pfl-hover','pfl-before'));
  }
  function dropTarget(el,key){
    function gap(e){
      if(!key)return;
      const index=Array.from(el.children).findIndex(child=>{
        const r=child.getBoundingClientRect();
        return e.clientY<r.top+r.height/2;
      });
      return index<0?el.children.length:index;
    }
    el.ondragover=e=>{
      if(!dragged||!key&&!dragged.zone)return;
      e.preventDefault();e.dataTransfer.dropEffect='move';
      el.classList.add('pfl-hover');
      el.querySelector('.pfl-before')?.classList.remove('pfl-before');
      if(key)el.children[gap(e)]?.classList.add('pfl-before');
    };
    el.ondragleave=e=>{
      if(!el.contains(e.relatedTarget)){
        el.classList.remove('pfl-hover');
        el.querySelector('.pfl-before')?.classList.remove('pfl-before');
      }
    };
    el.ondrop=e=>{
      if(!dragged||!key&&!dragged.zone)return;
      e.preventDefault();e.stopPropagation();
      const item=dragged,index=gap(e);clearDrag();move(item,key,index);
    };
  }
  function choices(anchor,item,i,n){
    const {zone,field,index,axis}=item,options=[];
    if(item.measure)options.push(['Value Field Settings…',()=>pivotMeasureSettings(proposal,index,v=>{
      modify(s=>s.values[index]=v);
    }),'Settings2']);
    if(zone==='pageFields')options.push(['Report filter…',()=>pivotPageChoice(proposal,field,selected=>modify(s=>{
      s.pages=s.pages.filter(p=>p.field!==field);
      if(selected)s.pages.push(selected);
    })),'Filter']);
    if(i>0)options.push(['Move up',()=>move(item,zone,i-1),'ArrowUp']);
    if(i<n-1)options.push(['Move down',()=>move(item,zone,i+2),'ArrowDown']);
    if(i>1)options.push(['Move to beginning',()=>move(item,zone,0),'ArrowUp']);
    if(i<n-2)options.push(['Move to end',()=>move(item,zone),'ArrowDown']);
    const calculated=proposal.calculated.some(f=>f.name===field);
    const grouped=proposal.groups.some(f=>f.name===field);
    for(const [to,label,img] of pivotZones){
      if((axis||grouped)&&!['rowFields','colFields'].includes(to)||calculated&&to!=='values'||zone===to)continue;
      options.push([(zone?'Move to ':'Add to ')+label,()=>move(item,to),img]);
    }
    if(item.measure)options.push(['Add to Values again',()=>move({field},'values'),'CopyPlus']);
    if(zone&&!axis)options.push(['Remove field',()=>move(item,null),'X']);
    pivotFieldMenu(anchor,options);
  }
  function drawFields(){
    const y=fields.scrollTop;
    fields.replaceChildren();
    const used=new Set([...proposal.rowFields,...proposal.colFields,...proposal.pageFields,...proposal.values.map(m=>m.field)]);
    const filter=search.value.toLowerCase().trim();
    const names=[...source.headings,...proposal.groups.map(g=>g.name),...proposal.calculated.map(c=>c.name)]
      .filter(v=>v.toLowerCase().includes(filter));
    if(az)names.sort(new Intl.Collator(undefined,{numeric:true,sensitivity:'base'}).compare);
    sort.setAttribute('aria-pressed',String(az));
    if(!names.length)fields.append(element('small','pfl-empty','No matching fields'));
    let limit=0;
    function more(){
      const slice=names.slice(limit,limit+200);
      const frag=document.createDocumentFragment();
      for(const field of slice){
        const item={field},checked=checkBox('',used.has(field));
        const label=element('span','',field);
        checked.el.setAttribute('aria-label',field);checked.row.title=field;checked.row.append(label);
        const row=element('div','pfl-entry'),options=button('Options for '+field,'ChevronDown',b=>choices(b,item));
        options.setAttribute('aria-haspopup','true');row.append(checked.row,options);
        if(proposal.calculated.some(f=>f.name===field))label.prepend(element('em','','ƒ '));
        checked.el.onchange=()=>{
          if(!checked.el.checked)move(item,null);
          else{
            const kind=fieldKind(field);
            move(item,kind==='number'?'values':kind==='date'?'colFields':'rowFields');
          }
        };
        dragSource(row,item);frag.append(row);
      }
      limit+=slice.length;
      if(limit<names.length){
        const next=action('More fields',()=>{next.remove();more()},'pfl-next');
        frag.append(next);
      }
      fields.append(frag);
    }
    more();fields.scrollTop=y;
  }
  function paint(){
    summary.textContent=proposal.name+' · '+(source.table?.name||source.s.name+'!'+selectionAddress(source.range));
    summary.title=summary.textContent;
    forms.value=proposal.reportLayout;totals.el.checked=!!proposal.subtotals;
    advanced.hidden=!prior;advanced.disabled=dirty;
    defer.row.hidden=!prior;
    apply.textContent=prior?'Update':'Create PivotTable';
    apply.setAttribute('aria-label',apply.textContent);apply.title=apply.textContent;
    apply.disabled=!proposal.values.length||!!prior&&!dirty;
    reset.hidden=!dirty;
    const active=pivotAreas(proposal);
    for(const [zone,box] of zones){
      const pos=box.scrollTop;
      box.replaceChildren();
      for(const [i,item] of active[zone].entries()){
        const label=item.axis?'∑ Values':item.measure?.caption||item.field;
        const page=zone==='pageFields'?proposal.pages.find(p=>p.field===item.field):null;
        const text=zone==='pageFields'?label+' · '+(page?.label??page?.value??'(All)'):label;
        const chip=button(text,null,b=>choices(b,item,i,active[zone].length));
        chip.className='pfl-chip'+(item.axis?' pfl-axis':'');
        chip.setAttribute('aria-haspopup','true');
        chip.append(iconSpan('GripVertical'),element('span','',text),iconSpan('ChevronDown'));
        chip.onkeydown=e=>{
          if(e.key==='Delete'&&!item.axis){e.preventDefault();move(item,null)}
          else if(e.altKey&&['ArrowUp','ArrowDown'].includes(e.key)){
            e.preventDefault();move(item,zone,e.key==='ArrowUp'?Math.max(0,i-1):i+2);
          }
        };
        dragSource(chip,item);box.append(chip);
      }
      box.scrollTop=pos;
    }
    drawFields();
    say(!proposal.values.length?'Add a field to Values to calculate the report.':
      !prior?'Create this report on a new worksheet.':dirty?'Unapplied changes · Update to refresh.':'Changes update the report immediately.');
    if(prior&&!dirty&&defer.el.checked)say('Changes will wait until you choose Update.');
  }
  forms.onchange=()=>modify(s=>{
    s.reportLayout=forms.value;s.subtotalTop=pivotGrouped(s);
    s.repeatFields=s.reportLayout==='tabular'?s.rowFields.slice(0,-1):[];
  });
  totals.el.onchange=()=>modify(s=>s.subtotals=totals.el.checked);
  defer.el.onchange=()=>{
    if(!defer.el.checked&&dirty&&proposal.values.length)commit();
    else paint();
  };
  search.oninput=()=>{fields.scrollTop=0;drawFields()};
  pane.onkeydown=e=>{
    if(e.key==='Escape'){
      e.preventDefault();
      if(e.target===search&&search.value){search.value='';search.oninput()}
      else detach(true);
    }else if(e.key==='Enter'&&e.target===search){
      e.preventDefault();fields.querySelector('input')?.focus();
    }
  };
  resetDraft();paint();
  pivotFieldPane={sync,detach,focus:()=>search.focus(),isOpen:v=>prior?.name===v.name&&sheetName===current().name};
  body.append(pane);body.classList.add('fields-open');
  $('toast').hidden=true;
  layout();highlight();search.focus({preventScroll:true});
}
