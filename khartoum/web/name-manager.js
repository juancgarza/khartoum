"use strict";
function nameItems(){
  const names=(book.names||[]).filter(n=>!n.hidden).map(n=>({name:n.name,scope:n.scope??null,item:n,
    kind:lambdaSpec(n.formula)?'function':'name',formula:n.formula,comment:n.comment||''}));
  for(const s of book.sheets)for(const table of s.tables||[]){
    const range=tableBody(table),rows=Math.max(0,range[3]-range[1]+1);
    names.push({name:table.name,item:table,kind:'table',table,sheet:s,scope:null,comment:table.comment||'',
      formula:nameAddress(range,s),value:rows.toLocaleString('en-US')+' rows × '+table.columns.length});
  }
  return names;
}
function nameValuePreview(names){
  const checks=[],records=[];
  for(const n of names){
    if(n.value!=null)continue;
    if(n.kind==='function'){
      n.value='λ ('+lambdaSpec(n.formula).args.join(formulaSeparator()+' ')+')';continue;
    }
    if(n.scope!=null&&book.sheets[n.scope]?.hidden){n.value='Hidden sheet';continue}
    try{
      const areas=nameAreas(n.formula,n.scope??book.index);
      if(areas.some(area=>book.sheets[area.i]?.hidden)){n.value='Hidden sheet';continue}
      if(areas.length>1){n.value=areas.length.toLocaleString('en-US')+' areas';continue}
      const area=areas[0],[l,t,r,d]=area.range;
      if(l!==r||d!==t){
        n.value=(d-t+1).toLocaleString('en-US')+' × '+(r-l+1).toLocaleString('en-US')+' cells';
        continue;
      }
      const cell=model.getCell(area.i,t+1,l+1);
      n.error=cell?.type===16;n.value=cell?.formatted||'0';continue;
    }catch{}
    checks.push({i:n.scope??book.index,x:a.x,y:a.y,formula:n.formula});
    records.push(n);
  }
  if(!checks.length)return;
  try{
    const results=model.probe(checks);
    results.forEach((cells,i)=>{
      const item=records[i],cell=cells[0];
      item.error=cell?.type===16;
      item.value=cells.length>1?cells.length.toLocaleString('en-US')+' values':cell?.text||'—';
    });
  }catch{
    for(const item of records)item.value='Preview unavailable';
  }
}
function nameUses(n){
  const hits=[],key=n.name.toUpperCase();
  for(const entry of workbookFormulas()){
    const {source,field,i,x,y,implicit}=entry;
    if(source===n.item)continue;
    const text=source[field];
    if(!text.toUpperCase().includes(key))continue;
    const value=(implicit?'=':'')+text;
    if(rewriteNamedReference(value,n.name,'_old_name_',n.scope,i)===value)continue;
    hits.push(x==null||implicit?entry.title||'Workbook formula':sheetPrefix(book.sheets[i].name)+ref(x,y));
  }
  return hits;
}
function confirmNameDeletion(record,manager){
  const hits=nameUses(record);
  const p=panel('Delete '+record.name+'?', 'Delete',()=>{
    change(()=>{book.names=book.names.filter(item=>item!==record.item)});
    manager.dialog.close();
  });
  p.content.append(element('small','',hits.length?
    hits.length+' references may change or return #NAME?. This check excludes names assembled as text.':
    'No direct formula references found. Names assembled as text are not checked.'));
  for(const label of hits.slice(0,6))p.content.append(element('code','',label));
  p.open();
}
function pasteNameDialog(input){
  const names=visibleNames();
  if(!names.length)throw Error('Define a workbook name or a name on this sheet first.');
  const options=selectInput('Paste name',names.map((item,i)=>[i,item.name+(item.scope==null?'':' · '+current().name)]),0);
  const formula=element('code','name-expression'),comment=element('small');
  options.size=Math.min(10,Math.max(3,names.length));
  let start=input?.selectionStart,end=input?.selectionEnd;
  const p=panel('Paste Name','Insert',()=>{
    const item=names[+options.value];
    const text=item.name+(lambdaSpec(item.formula)?'(':'');
    if(input){
      input.setRangeText(text,start,end,'end');
      start=end=start+text.length;
      input.dispatchEvent(new Event('input'));
    }else p.dialog.addEventListener('close',()=>startEdit('='+text),{once:true});
  });
  p.dialog.classList.add('paste-names');
  options.onchange=()=>{const n=names[+options.value];formula.textContent=localFormula('='+n.formula,book,n.scope??book.index);comment.textContent=n.comment||''};
  options.ondblclick=()=>p.form.requestSubmit();
  options.onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();p.form.requestSubmit()}};
  p.content.append(options,formula,comment);
  if(!input){
    p.footer.prepend(action('Paste list',()=>attempt(()=>{pasteNameList(names);p.dialog.close()}),'outline'));
    p.content.append(element('small','','Paste list writes names and their definitions in two columns starting at '+ref(a.x,a.y)+'.'));
  }else{
    p.dialog.onclose=()=>{
      p.dialog.remove();input.focus({preventScroll:true});
      input.setSelectionRange(start,end);updateEditor(input);
    };
  }
  options.onchange();
  transferring=true;
  try{p.open(options)}finally{transferring=false}
}
function manageNames(){
  const panelView=panel('Name Manager',null),items=nameItems();
  const {dialog,content,footer}=panelView;
  dialog.classList.add('name-panel');footer.lastChild.textContent='Close';
  const query=textInput('Search names'),scope=selectInput('Filter names',[
    ['all','All names'],['book','Workbook scope'],['sheet','Worksheet scope'],['current','Current sheet'],
    ['name','Defined names'],['function','LAMBDA functions'],['table','Table names'],['error','Names with errors'],['valid','Names without errors']
  ]);
  const list=element('div','name-list'),detail=element('div','name-detail'),pageSize=10;
  const previous=action('Previous',()=>{page--;draw()}),next=action('Next',()=>{page++;draw()}),count=element('small');
  const order=selectInput('Sort names',[['name','By name'],['scope','By scope'],['kind','By type']]);
  let matches=[],page=0,selected;
  function after(action){dialog.addEventListener('close',()=>attempt(action),{once:true});dialog.close()}
  const label=n=>n.scope==null?'Workbook':book.sheets[n.scope].name;
  function choose(n){
    selected=n;detail.replaceChildren();
    for(const button of list.children)button.setAttribute('aria-pressed',String(button.dataset.name===n?.name&&button.dataset.scope===String(n?.scope)));
    if(!n){detail.append(element('small','','No visible names match.'));return}
    const expression=element('code','name-expression',localFormula('='+n.formula,book,n.scope??book.index));
    const title=element('b','',n.name);
    const tools=group(title,flexSpace());
    let target;
    try{target=nameDestination(n.formula,n.scope??book.index)}catch{}
    if(target)tools.append(action('Go To',()=>after(()=>goTo(target)),'outline'));
    const shadowed=n.scope==null&&n.kind!=='table'&&lookupDefinition(n.name)!==n.item;
    if(!shadowed)tools.append(action('Use',()=>after(()=>startEdit('='+nameReference(n)+(n.kind==='function'?'(':''))),'outline'));
    if(n.kind==='table'){
      if(!n.sheet.hidden)tools.append(action('Table…',()=>after(()=>{
        goTo(quoteSheet(n.sheet.name)+'!'+ref(...n.table.range));tablePanel();
      }),'outline'));
    }else{
      tools.append(action('Edit',()=>after(()=>editDefinedName(n.item,n.kind==='function')),'outline'),
        action('Delete',()=>attempt(()=>confirmNameDeletion(n,panelView)),'outline'));
    }
    detail.append(tools,expression);
    if(n.comment)detail.append(element('small','',n.comment));
    if(shadowed)detail.append(element('small','','A local name takes precedence on this sheet.'));
  }
  function draw(){
    const start=page*pageSize,rows=matches.slice(start,start+pageSize);
    list.replaceChildren();
    nameValuePreview(rows);
    previous.disabled=!page;next.disabled=start+rows.length>=matches.length;
    count.textContent=matches.length?(start+1)+'–'+(start+rows.length)+' of '+matches.length:'0 names';
    for(const n of rows){
      const button=action('',()=>choose(n),'name-item');
      button.dataset.name=n.name;button.dataset.scope=String(n.scope);
      button.title=n.name+' · '+label(n)+'\n'+localFormula('='+n.formula,book,n.scope??book.index)+(n.comment?'\n'+n.comment:'');
      button.append(element('b','',n.name),element('span',n.error?'name-error':'',n.value),
        element('small','',label(n)),element('small','',n.kind==='table'?'Table':n.kind==='name'?'Name':'Function'));
      list.append(button);
    }
    choose(rows.includes(selected)?selected:rows[0]);
  }
  function update(){
    const type=scope.value,find=query.value.trim().toLowerCase();
    let visible=items.filter(n=>[n.name,label(n),n.comment,n.formula,localExpression(n.formula,n.scope??book.index)].some(v=>v.toLowerCase().includes(find)));
    if(['error','valid'].includes(type)){
      // Calculations run against a detached copy. Load in small batches so a
      // single broad array cannot exhaust a whole worksheet query budget.
      for(let i=0;i<visible.length;i+=32)nameValuePreview(visible.slice(i,i+32));
      visible=visible.filter(n=>!!n.error===(type==='error'));
    }else if(type!=='all')visible=visible.filter(n=>type==='book'?n.scope==null:type==='sheet'?n.scope!=null:
      type==='current'?n.scope===book.index:n.kind===type);
    const key=n=>order.value==='scope'?label(n):n[order.value];
    matches=visible.sort((a,b)=>key(a).localeCompare(key(b))||a.name.localeCompare(b.name));page=0;draw();
  }
  const headings=element('div','name-head');
  for(const label of ['Name','Value','Scope','Type'])headings.append(element('small','',label));
  content.append(group(query,scope,order),headings,list,group(previous,count,next),detail);
  footer.prepend(action('New name…',()=>after(()=>editDefinedName(null,false)),'outline'),
    action('New function…',()=>after(()=>editDefinedName(null,true)),'outline'),
    action('From selection…',()=>after(createSelectionNames),'outline'));
  query.oninput=scope.onchange=order.onchange=update;
  update();panelView.open(query);
}
