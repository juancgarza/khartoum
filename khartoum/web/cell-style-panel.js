'use strict';
function styleFields(ui,editor){
  const {item,old}=editor;
  const name=textInput('Style name',item.name);
  name.maxLength=255;name.disabled=old?.builtinId!=null;
  const includes=element('div','style-includes');
  includes.setAttribute('role','group');includes.setAttribute('aria-label','Style includes');
  const boxes=new Map();
  for(const key of cellStyleKeys){
    const check=checkBox(stylePartLabel(key),item.groups.includes(key));
    check.el.disabled=old?.builtinId===0;
    boxes.set(key,check.el);includes.append(check.row);
  }
  ui.content.append(labelled('Style name',[name]),labelled('Style includes',[includes]));
  return {
    focus:name.disabled?null:name,
    include(changes){
      for(const [key,fields] of Object.entries(cellStyleParts))if(fields.some(k=>k in changes))boxes.get(key).checked=true;
    },
    save(format){
      const groups=cellStyleKeys.filter(k=>boxes.get(k).checked);
      const next=saveCellStyle({...item,name:name.value,format,groups},old);
      editor.done(next);
    }
  };
}
function styleSample(el,st,text,large=false){
  const bg=st.bg||'';
  el.textContent=text;el.title=text;
  Object.assign(el.style,{
    fontFamily:st.font||'var(--sans)',fontSize:Math.min(large?23:16,Math.max(12,st.size||(large?16:13)))+'px',
    fontWeight:st.bold?'700':'400',fontStyle:st.italic?'italic':'normal',
    textDecoration:[st.underline?'underline':'',st.strike?'line-through':''].join(' ').trim(),
    color:displayColor(st.color||'',bg),backgroundColor:bg||'var(--surface)',
    boxShadow:edgeShadow(st)||'',textAlign:st.align||'center'
  });
}
function styleUsage(){
  const counts=new Map();
  for(const s of book.sheets)for(const map of [s.styles,s.rowStyles,s.columnStyles])if(map){
    for(const st of Object.values(map)){
      if(!st.styleName||st.implicitStyle)continue;
      const id=styleKey(st.styleName);
      if(!counts.has(id))counts.set(id,{cells:0,bands:0,sheets:new Set()});
      const use=counts.get(id);use.sheets.add(s);
      if(map===s.styles)use.cells++;else use.bands++;
    }
  }
  return counts;
}
function cellStyleGallery(){
  const base=styleAt(a.x,a.y),ui=panel('Cell styles','Apply',()=>applyCellStyle(selected));
  const search=textInput('Find a style','','search'),content=element('div','style-list');
  const detail=element('div','style-detail'),preview=element('div','style-preview');
  const name=element('strong','style-name'),groups=element('small'),uses=element('small','style-uses');
  const tools=element('div','style-tools'),items=element('div','style-layout');
  let selected,counts,categories,buttons=[];
  function choose(item){
    selected=item;name.textContent=item.name;
    const st=structuredClone(base);setNamedFormat(st,item);
    const value=valueAt(a.x,a.y),n=numberAt(a.x,a.y,value);
    let label=value||item.name;
    if(n!=null)label=renderedValue(value,n,st);
    else if(item.groups.includes('NumberFormat')&&decimalFormat(st))label=renderedValue('1234.5',1234.5,st);
    styleSample(preview,st,label,true);
    const used=counts.get(styleKey(item.name)),plural=(n,word)=>n.toLocaleString('en-US')+' '+word+(n===1?'':'s');
    uses.textContent=item.builtinId===0?'Workbook default':used?[plural(used.cells,'cell'),used.bands?plural(used.bands,'row or column'):null,
      plural(used.sheets.size,'sheet')].filter(Boolean).join(' · '):'Not used yet';
    groups.textContent=item.groups.map(stylePartLabel).join(' · ')||'No formats included';
    drop.disabled=item.builtinId===0;
    for(const b of buttons){
      b.setAttribute('aria-pressed',String(b.item===item));b.tabIndex=b.item===item?0:-1;
    }
    ui.ok.disabled=false;
  }
  function draw(){
    buttons=[];content.replaceChildren();
    const q=styleKey(search.value);
    for(const [category,list] of categories){
      const show=list.filter(st=>!q||styleKey(st.name).includes(q));
      if(!show.length)continue;
      const grid=element('div','style-cards');
      grid.setAttribute('role','group');grid.setAttribute('aria-label',category);
      if(category==='Themed cell styles')grid.classList.add('accents');
      content.append(element('h3','',category),grid);
      // Bound the DOM even for files with thousands of copied formats.
      for(const item of show.slice(0,240)){
        const card=action(item.name,()=>choose(item),'style-card');
        card.item=item;
        const sample=element('span');styleSample(sample,selectStyleParts(item.format,item.groups),item.name);
        card.replaceChildren(sample);
        card.ondblclick=()=>{choose(item);ui.form.requestSubmit()};
        card.oncontextmenu=e=>{e.preventDefault();choose(item);edit('modify')};
        card.onkeydown=e=>{
          const j=buttons.indexOf(card),cols=getComputedStyle(grid).gridTemplateColumns.split(' ').length;
          const step=({ArrowLeft:-1,ArrowRight:1,ArrowUp:-cols,ArrowDown:cols,Home:-j,End:buttons.length-1-j})[e.key];
          if(step==null)return;
          e.preventDefault();
          const next=buttons[Math.max(0,Math.min(buttons.length-1,j+step))];
          choose(next.item);next.focus();next.scrollIntoView({block:'nearest'});
        };
        buttons.push(card);grid.append(card);
      }
      if(show.length>240)content.append(element('small','',show.length+' styles · Search to narrow the list.'));
    }
    detail.hidden=!buttons.length;ui.ok.disabled=!buttons.length;
    if(!buttons.length)content.append(element('p','','No matching cell styles.'));
    else{
      choose(buttons.find(b=>b.item===selected)?.item||buttons[0].item);
      const match=buttons.find(b=>b.item===selected);
      if(ui.dialog.open)match.scrollIntoView({block:'nearest'});
    }
  }
  function refresh(next){
    counts=styleUsage();categories=builtinCellStyles();
    const byName=next?.name||base.styleName||normalDefinition().name;
    selected=[...categories.values()].flat().find(item=>styleKey(item.name)===styleKey(byName));
    search.value='';draw();
  }
  function edit(mode){
    const old=mode==='modify'?selected:null;
    const item=old?structuredClone(old):mode==='new'?
      {name:'',format:selectStyleParts(styleAt(a.x,a.y)),groups:[...cellStyleKeys]}:
      {name:(selected.name.slice(0,249)+' copy'),format:structuredClone(selected.format),groups:[...selected.groups]};
    const title=old?'Modify cell style':mode==='new'?'New cell style':'Duplicate cell style';
    formatCellsDialog('Font',{item,old,title,hint:old?'Updates linked cells':selectedSummary(),done:refresh});
  }
  function remove(){
    const item=selected;
    const ask=panel('Delete cell style','Delete',()=>{
      change(()=>changeStyleDefinitions([{old:item,item:null}]),true);refresh(normalDefinition());
    });
    ask.content.append(element('p','','Remove “'+item.name+'” from this workbook and its linked cells? Direct formatting is kept.'));
    ask.open();
  }
  const drop=action('Delete',remove);
  const create=action('New style…',()=>edit('new'),'outline','Plus');
  const merge=action('Merge styles…',()=>mergeStylePanel(refresh),'outline');
  ui.dialog.classList.add('styles-dialog');
  search.oninput=draw;
  const controls=group(search,create,merge);controls.classList.add('style-search');
  const address=element('span','sample-address',selectedSummary());
  tools.append(action('Modify…',()=>edit('modify')),action('Duplicate…',()=>edit('copy')),drop);
  detail.setAttribute('aria-live','polite');
  detail.append(address,preview,name,groups,uses,tools);
  items.append(content,detail);ui.content.append(controls,items);
  refresh();ui.open(search);
  buttons.find(b=>b.item===selected)?.scrollIntoView({block:'nearest'});
}
async function readStyleFile(file){
  if(!file||file.size>64*1024*1024)throw Error('Choose a workbook up to 64 MB.');
  let items;
  if(/\.khartoum$/i.test(file.name))items=JSON.parse(await file.text()).cellStyles;
  else{
    const files=unpackWorkbook(new Uint8Array(await file.arrayBuffer()));
    items=rawStyles(files,themeColors(files)).items;
  }
  validateStyleCatalog({cellStyles:items});
  const named=(items||[]).filter(st=>st.builtinId!==0&&!st.hidden);
  if(!named.length)throw Error('This file has no named styles beyond Normal.');
  return named;
}
function mergeStylePanel(done){
  let items=[],operations=[];
  const ui=panel('Merge styles','Merge',()=>{
    if(!operations.length)throw Error('Choose a workbook with styles to merge.');
    change(()=>changeStyleDefinitions(operations),true);
    done(operations[0].item);
  });
  const file=textInput('Style source','','file');file.accept=officeXMLPicker+',.khartoum';
  const replace=checkBox('Replace styles with matching names');
  const summary=element('small'),list=element('div','style-import');
  function preview(){
    const names=new Map([...[...builtinCellStyles().values()].flat(),...(book.cellStyles||[])].map(st=>[styleKey(st.name),st]));
    const builtins=new Map([...names.values()].filter(n=>n.builtinId!=null).map(st=>[st.builtinId,st]));
    const claimed=new Set();
    operations=[];list.replaceChildren();let kept=0;
    for(const incoming of items){
      const old=names.get(styleKey(incoming.name))||builtins.get(incoming.builtinId);
      if(old&&(!replace.el.checked||old.builtinId===0)){kept++;continue}
      const id=styleKey(old?.name||incoming.name);
      if(claimed.has(id)){kept++;continue}
      claimed.add(id);
      const item={...incoming};
      if(old){
        item.name=old.name;
        if(old.builtinId!=null){item.builtinId=old.builtinId;item.customBuiltin=true}
        else delete item.builtinId;
      }
      operations.push({item,old});
      if(operations.length<=120){
        const row=element('div','style-merge-row'),text=element('span');
        styleSample(text,selectStyleParts(item.format,item.groups),item.name);
        row.append(text,element('small','',old?'Replace':'Add'));list.append(row);
      }
    }
    summary.textContent=operations.length+' to merge · '+kept+' kept as they are';
    ui.ok.disabled=!operations.length;
  }
  file.onchange=async()=>{
    items=[];preview();ui.message.textContent='';
    const chosen=file.files[0];if(!chosen)return;
    try{
      const source=await readStyleFile(chosen);
      if(file.files[0]===chosen){items=source;preview()}
    }catch(e){ui.message.textContent=e.message}
  };
  replace.el.onchange=preview;
  ui.ok.disabled=true;
  ui.content.append(element('p','','Copy cell styles from an Excel or Khartoum workbook. Normal and all worksheet data stay in place.'),
    file,replace.row,summary,list);
  ui.open();
}
