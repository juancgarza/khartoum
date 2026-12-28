"use strict";
function transformInitialSource(){
  const table=tableAt();
  if(table)return {kind:'range',ref:table.name+'[#All]'};
  if(!activeBlock()&&a.x===b.x&&a.y===b.y)return {kind:'sheet',ref:quoteSheet(current().name)+'!$A$1',header:true};
  return {kind:'range',ref:absoluteTableRange(rect(),current().name),header:true};
}
function chooseTransformSource({currentSource,owner,connection,merge=false,self=false,from},done){
  const initial=currentSource||transformInitialSource();
  let read,dispose;
  const title=from?'Get data':merge?'Choose second source':'Change source';
  const ui=panel(title,'Use source',async()=>{
    const result=await read();
    if(!self||result.kind!=='current')validTransformSource(result);
    if(!ui.dialog.open)return false;
    await done(result,()=>ui.dialog.open);
  });
  ui.dialog.classList.add('query-input');
  const tables=[],sheets=[],names=[];
  for(const s of book.sheets){
    if(s===owner||s.hidden)continue;
    sheets.push([quoteSheet(s.name)+'!$A$1',s.name+(s.query?' · Linked result':'')]);
    for(const t of s.tables||[])tables.push([t.name+'[#All]',t.name+' · '+s.name]);
  }
  for(const n of book.names||[])if(n.scope==null){
    try{const {i}=sourceArea(n.name);if(!book.sheets[i].hidden&&owner!==book.sheets[i])names.push([n.name,n.name+' · '+book.sheets[i].name])}catch{}
  }
  const saved=(book.transforms||[]).filter(c=>c!==connection).map(c=>c.name);
  const matches=value=>value.some(([name])=>name===initial.ref);
  let start=initial.pick?.mode||initial.kind;
  if(start==='range'&&matches(tables))start='table';
  if(start==='range'&&matches(names))start='name';
  const choices=[['range','Worksheet range'],['table','Excel table'],['name','Named range'],['sheet','Entire worksheet'],
    ['series','Date or number series'],['connection','Saved connection'],...self?[['current','Current result']]:[],['workbook','Excel workbook'],['combine','Combine files'],...start==='document'?[['document','Power Query CSV']]:[],['file','Text, CSV or JSON file'],['local','Embedded SQLite'],['sheets','Workbook SQL']].filter(([k])=>
      ({table:tables.length,name:names.length,sheet:sheets.length,connection:saved.length})[k]!==0);
  const kind=selectInput('Source type',choices,from||(choices.some(([k])=>k===start)?start:choices[0][0]));
  const body=element('div','query-options');
  const header=checkBox('Use first row as headers',initial.header!==false);
  function paint(){
    dispose?.();dispose=null;
    ui.ok.disabled=false;
    ui.message.textContent='';body.replaceChildren();
    const k=kind.value,existing=k===start;
    const navigate=k==='combine'||k==='workbook';
    ui.dialog.classList.toggle('query-navigator',navigate);
    if(navigate){
      const picker=fileNavigator(ui,body,k,existing?initial:null);
      read=picker.read;dispose=picker.close;
    }else if(k==='current'){
      body.append(element('p','','Use the result of the previous step as the second input.'));
      read=()=>({kind:'current'});
    }else if(k==='range'){
      const area=textInput('Input range',existing?initial.ref:absoluteTableRange(tableRange(current(),true),current().name));
      body.append(labelled('Range',[area]),header.row,element('p','','Ranges keep fixed boundaries. Use a table or an entire worksheet to follow new rows.'));
      read=()=>{
        const {i,range}=sourceArea(area.value);
        if(book.sheets[i]===owner||book.sheets[i].hidden)throw Error('Choose a visible input worksheet other than the output.');
        return {kind:'range',ref:absoluteTableRange(range,book.sheets[i].name),header:header.el.checked};
      };
    }else if(['table','name','sheet','connection'].includes(k)){
      const opts=({table:tables,name:names,sheet:sheets,connection:saved})[k];
      const picker=selectInput('Input data',opts,existing?(k==='connection'?initial.name:initial.ref):null);
      if(!picker.value)picker.selectedIndex=0;
      body.append(labelled('Input',[picker]));
      if(k==='sheet'||k==='name')body.append(header.row);
      if(k==='sheet')body.append(element('p','','Linked results follow the refreshed query size. Other sheets use the occupied range starting at A1.'));
      read=()=>k==='connection'?{kind:k,name:picker.value}:k==='table'?{kind:'range',ref:picker.value}:
        {kind:k==='name'?'range':'sheet',ref:picker.value,header:header.el.checked};
    }else if(k==='series'){
      read=transformSeriesFields(body,existing?initial:null);
    }else if(k==='document'){
      const file=textInput('Choose a replacement CSV','','file');
      file.accept='.csv,.tsv,.txt';
      body.append(element('p','',initial.name+' · '+documentDescription(initial.pick)),file,
        element('p','','The original CSV settings are kept. The first row stays in the input until a step promotes it to headers.'));
      read=async()=>file.files[0]?readQueryDocument(file.files[0],initial.pick):initial;
    }else if(k==='file'){
      const file=textInput('Choose a local file','','file');
      file.accept='.csv,.txt,.tsv,.json';
      const separator=selectInput('File format',[['','Detect from filename'],[',','Comma'],[';','Semicolon'],['\t','Tab'],['|','Pipe'],['json','JSON records']]);
      if(existing)body.append(element('p','',initial.name+' · Choose a new file to replace this snapshot and rerun the steps.'));
      body.append(file,labelled('Format',[separator]),element('p','','CSV and TSV use the first row as headers. JSON accepts an array of objects. A copy of the input is saved in this workbook.'));
      read=async()=>{
        const picked=file.files[0];
        if(!picked&&existing)return initial;
        if(!picked)throw Error('Choose a file.');
        if(picked.size>transformDataLimit)throw Error('Use a file up to 16 MiB.');
        return transformFromFile(await picked.text(),picked.name,separator.value);
      };
    }else{
      const sql=textInput('Read-only SQL',existing?initial.sql:k==='sheets'?fastSelect(sheets[0]?.[1].replace(/ · Linked result$/,'')||current().name):'SELECT name FROM sqlite_schema WHERE type = \'table\'','textarea');
      const library=(book.queries||[]).filter(q=>q.source===k&&readSQL(q.sql));
      if(library.length){
        const picker=selectInput('Use saved SQL',[['','Choose a saved query…'],...library.map((v,i)=>[i,v.name])]);
        picker.onchange=()=>{if(picker.value)sql.value=library[+picker.value].sql};
        body.append(picker);
      }
      sql.rows=6;
      body.append(labelled('Read-only SQL',[sql]),element('p','',k==='local'?'Runs against the SQLite database stored in this workbook.':'Reads a snapshot of workbook sheets. Select a linked sheet directly for ordered refresh.'));
      read=()=>({kind:k,sql:sql.value.trim()});
    }
  }
  ui.dialog.addEventListener('close',()=>dispose?.(),{once:true});
  kind.onchange=paint;
  ui.content.append(labelled('Get data from',[kind]),body);
  paint();ui.open(kind);
}
// Pure graph check for saved plans. No database calls or worker requests
// happen here, including on workbook open, renaming or deleting a query.
function transformDependencies(plan,owner,record){
  const stack=new Set([owner,record].filter(Boolean)),seen=new Set();
  function visit(p){
    for(const src of planSources(p)){
      let item,next;
      if(src.kind==='connection'){
        item=book.transforms?.find(c=>c.name.toUpperCase()===src.name.toUpperCase());
        if(!item)throw Error('Missing source · '+src.name);
        next=item.plan;
      }else if(src.kind==='sheet'||src.kind==='range'){
        const area=transformArea(src);
        item=book.sheets[area.i];
        if(item.hidden)throw Error('Unhide the input worksheet before using it.');
        if(area.table?.queryName){
          if(item===owner)throw Error('A query cannot use its output worksheet as input.');
          item=queryConnection(area.table);next=item.plan;
        }else if(item.query?.source==='transform')next=item.query.plan;
      }else continue;
      if(stack.has(item)||stack.size>=32)throw Error('Circular or overly deep query dependency · '+item.name);
      if(!next||seen.has(item))continue;
      stack.add(item);visit(next);stack.delete(item);seen.add(item);
    }
  }
  visit(plan);
}
function saveTransform(name,plan,prior){
  if(!name||name.length>255)throw Error('Use a connection name of 1–255 characters.');
  if((book.transforms||[]).some(item=>item!==prior&&item.name.toUpperCase()===name.toUpperCase()))throw Error('Use a unique connection name.');
  if(!prior&&book.transforms?.length>=100)throw Error('Use up to 100 saved connections.');
  transformDependencies(plan,null,prior);
  change(()=>{
    if(prior){
      const old=prior.name.toUpperCase();
      for(const {source} of transformSources())if(source.kind==='connection'&&source.name.toUpperCase()===old)source.name=name;
      for(const {t} of queryTableLinks())if(t.queryName.toUpperCase()===old)t.queryName=name;
      prior.plan=structuredClone(plan);prior.name=name;
    }else (book.transforms??=[]).push({name,plan:structuredClone(plan)});
  },true);
  notice('Saved connection · '+name);
}
function transformManager(){
  const ui=panel('Queries & Connections',null);
  ui.dialog.classList.add('query-manager');
  const open=fn=>{ui.dialog.close();fn()};
  const list=element('div','query-options');
  ui.content.append(group(action('New query',()=>open(()=>transformEditor()),'primary','Plus'),
    action('Refresh all queries',()=>open(()=>refreshLinks(true)),'outline','RefreshCw')),list);
  if(pendingQueryFiles.has(book)){
    const count=pendingQueryFiles.get(book).waiting.length;
    const pending=element('div','query-file-card');
    pending.append(element('b','',count+' Excel '+(count===1?'query needs':'queries need')+' local files'),
      element('small','','Choose replacements and compare them with the saved results before connecting.'),
      action('Reconnect files…',()=>reconnectQueryDialog(ui),'outline','FolderOpen'));
    ui.content.insertBefore(pending,list);
  }
  if(fileQueryInputs().length)ui.content.insertBefore(action('Make inputs editable…',()=>editableInputsDialog(ui),'outline','Table2'),list);
  function paint(){
    list.replaceChildren();
    function card(title,detail,actions){
      const info=element('div','query-info');info.append(element('b','',title),element('small','',detail));
      const row=group(info,...actions);row.classList.add('query-card');list.append(row);
    }
    for(const s of book.sheets)if(s.query&&!s.hidden){
      const q=s.query,actions=[action('Open',()=>open(()=>switchTo(book.sheets.indexOf(s))),'outline')];
      if(q.source==='transform')actions.push(action('Edit',()=>open(()=>transformEditor({sheet:s})),'outline'),
        action('Duplicate',()=>open(()=>transformEditor({copy:q.plan})),'outline'));
      else actions.push(action('Refresh',()=>open(()=>{switchTo(book.sheets.indexOf(s));refreshLinks(false,[s])}),'outline'));
      card(s.name,sourceNames[q.source]+' · '+(q.height-1).toLocaleString()+' rows'+(q.plan?' · '+q.plan.steps.length+' steps':''),actions);
    }
    for(const c of book.transforms||[]){
      const link={source:{kind:'connection',name:c.name},steps:[]};
      const linked=queryTableLinks().filter(({t})=>t.queryName.toUpperCase()===c.name.toUpperCase());
      card(c.name,(linked.length?linked.map(({t})=>t.name).join(', '):'Connection only')+' · '+c.plan.steps.length+' steps',[
        ...(linked.length?[action('Refresh',()=>open(()=>refreshLinks(false,linked.map(v=>v.t))),'outline')]:[]),
        action('Edit',()=>open(()=>transformEditor({connection:c})),'outline'),
        action('Load',()=>open(()=>transformEditor({copy:link})),'outline'),
        action('Remove',()=>{
          if(linked.length){ui.message.textContent='Unlink '+linked[0].t.name+' before removing this connection.';return}
          const dependent=[...transformSources()].find(({source})=>source.kind==='connection'&&source.name.toUpperCase()===c.name.toUpperCase());
          if(dependent){ui.message.textContent='Still used by '+dependent.title+'.';return}
          const ask=panel('Remove connection','Remove',()=>{
            change(()=>{book.transforms.splice(book.transforms.indexOf(c),1)},true);ui.message.textContent='';paint();
          });
          ask.content.append(element('p','','Remove '+c.name+' and its saved steps from this workbook?'));ask.open();
        },'outline')]);
    }
    if(!list.children.length&&!pendingQueryFiles.has(book))list.append(element('p','','No queries yet. Start with a worksheet, file or local SQL query.'));
  }
  paint();ui.open();
}
