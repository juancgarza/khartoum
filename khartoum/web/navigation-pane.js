'use strict';
let navigationPane=null;
function openNavigation(){
  if(innerWidth<=1020)explanationPane?.detach();
  if(navigationPane)return navigationPane.focus();
  const pane=element('aside'),host=$('sheetBody');
  pane.id='navigationPane';pane.setAttribute('aria-label','Navigation');
  const close=button('Close Navigation','X',()=>detach(true));
  const head=group(element('h2','','Navigation'),element('div','grow'),close);
  const search=textInput('Search sheets and objects','','search');
  search.id='navigationSearch';search.placeholder='Find a sheet or object';
  const find=element('div','nav-search');find.innerHTML=icon('Search');find.append(search);
  const type=selectInput('Filter by type',[['','All items'],...Object.entries(navigationKinds).map(([k,v])=>[k,v[2]])]);
  const collapse=button('Collapse all sheets','FoldVertical',()=>foldAll(false));
  const expand=button('Expand all sheets','UnfoldVertical',()=>foldAll(true));
  const filters=group(type,expand,collapse);
  const tree=element('div','nav-tree');tree.id='navigationTree';tree.tabIndex=0;
  tree.setAttribute('role','tree');tree.setAttribute('aria-label','Sheets and objects');
  tree.setAttribute('aria-description','Arrow keys browse. Enter goes to the item. Shift+F10 opens its menu.');
  search.setAttribute('aria-controls',tree.id);type.setAttribute('aria-controls',tree.id);
  const empty=element('div','nav-empty'),clear=action('Clear filters',reset,'outline');
  empty.append(element('strong','','No matching items'),clear);
  const status=element('div','nav-status');status.setAttribute('role','status');status.setAttribute('aria-atomic','true');
  pane.append(head,find,filters,tree,empty,status);
  const expanded=new Set(),foldedMatches=new Set(),limits=new Map();
  let index=[],visible=[],cursor='',selected='',owner=null,active=null,lastIndex=-1;
  let nodes=new Map(),query='',timer=0;
  function detach(redraw=false){
    clearTimeout(timer);
    if(!menu.hidden)menu.hidden=true;
    pane.remove();host.classList.remove('navigation-open');navigationPane=null;
    if(redraw){layout();highlight();focusGrid()}
  }
  function revealCursor(){
    const row=nodes.get(cursor)?.firstChild;
    if(!row)return;
    const bounds=tree.getBoundingClientRect(),rect=row.getBoundingClientRect();
    if(rect.top<bounds.top)tree.scrollTop-=bounds.top-rect.top;
    else if(rect.bottom>bounds.bottom)tree.scrollTop+=rect.bottom-bounds.bottom;
  }
  function highlightRow(key,scroll){
    nodes.get(cursor)?.classList.remove('nav-cursor');
    cursor=key;
    const target=nodes.get(key);
    if(!target){tree.removeAttribute('aria-activedescendant');return}
    target.classList.add('nav-cursor');tree.setAttribute('aria-activedescendant',target.id);
    if(scroll)revealCursor();
  }
  function selectItem(entry){
    nodes.get(selected)?.setAttribute('aria-selected','false');
    selected=entry.key;nodes.get(selected)?.setAttribute('aria-selected','true');
  }
  function row(entry,container,open,children){
    const sheet=entry.kind==='sheet',more=entry.kind==='more',id=entry.key;
    const [noun,img]=more?['More','ChevronDown']:navigationKinds[entry.kind];
    const node=element('div',sheet?'nav-branch':'nav-item');
    node.id='nav-'+id;node.setAttribute('role','treeitem');node.setAttribute('aria-level',sheet?'1':'2');
    node.setAttribute('aria-selected',String(id===selected));
    const line=element('div','nav-line');
    const label=element('span','nav-title',entry.label),glyph=element('span','nav-glyph');
    glyph.innerHTML=icon(entry.hidden?'EyeOff':sheet&&entry.tab.chartSheet?'ChartColumn':img);
    const parts=[entry.label,sheet&&entry.tab.chartSheet?'Chart sheet':!more?noun:''];
    if(sheet){
      const twist=element('span','nav-twist');line.append(twist);
      if(children||children===null){
        node.setAttribute('aria-expanded',String(open));
        twist.innerHTML=icon(open?'ChevronDown':'ChevronRight');
        twist.onclick=e=>{e.stopPropagation();tree.focus({preventScroll:true});toggle(entry,!open)};
      }
      if(entry.tab.tabColor)glyph.style.color=entry.tab.tabColor;
      if(entry.i===book.index)node.setAttribute('aria-current','true');
    }
    line.append(glyph,label);
    if(entry.hidden){
      line.append(element('small','nav-tag','Hidden'));parts.push('Hidden');
    }else if(sheet&&children){
      line.append(element('small','nav-count',String(children)));
    }else if(entry.address&&entry.label!==entry.address){
      line.append(element('small','nav-address',entry.address));parts.push(entry.address);
    }
    if(entry.detail&&entry.detail!==entry.label)parts.push(entry.detail);
    if(!more&&navigationActions(entry).length){
      const moreButton=element('span','nav-more');moreButton.innerHTML=icon('Ellipsis');
      moreButton.title='Actions for '+entry.label;moreButton.setAttribute('aria-hidden','true');
      moreButton.onclick=e=>{e.stopPropagation();options(entry,moreButton)};
      line.append(moreButton);node.setAttribute('aria-haspopup','menu');
      line.oncontextmenu=e=>{
        e.preventDefault();e.stopPropagation();
        options(entry,{getBoundingClientRect:()=>({left:e.clientX,bottom:e.clientY,top:e.clientY})});
      };
    }
    line.title=parts.filter(Boolean).join(' · ');node.setAttribute('aria-label',line.title);
    line.onclick=()=>activate(entry);
    node.append(line);container.append(node);nodes.set(id,node);visible.push(entry);
    return node;
  }
  function refresh(preferred=cursor,scroll=false){
    const top=tree.scrollTop,fragment=document.createDocumentFragment();
    const terms=search.value.toLocaleLowerCase().replaceAll('$','').trim().split(/\s+/).filter(Boolean);
    const kind=type.value;
    query=terms.join(' ')||kind;
    nodes=new Map();visible=[];
    let sheets=0,hits=0;
    for(const item of index){
      const sheetHit=(!kind||kind==='sheet')&&navigationMatches(item,terms);
      const opened=!!(query?!foldedMatches.has(item.tab.name):expanded.has(item.tab.name));
      const children=kind==='sheet'||item.hidden?[]:(opened||query?item.children():[]);
      const results=query?children.filter(v=>(!kind||v.kind===kind)&&navigationMatches(v,terms)):children;
      if(!sheetHit&&!results.length)continue;
      hits+=query?Number(sheetHit)+results.length:0;sheets++;
      const slots=query||opened?results.length:null;
      const node=row(item,fragment,opened,item.hidden?0:slots);
      if(!opened||!results.length)continue;
      const list=element('div','nav-group');list.setAttribute('role','group');node.append(list);
      const limit=limits.get(item.tab.name)||100;
      for(const child of results.slice(0,limit))row(child,list);
      if(limit<results.length)row({key:item.key+'-more',kind:'more',i:item.i,tab:item.tab,
        label:'Show '+Math.min(100,results.length-limit)+' more'},list);
    }
    tree.replaceChildren(fragment);empty.hidden=!!sheets;tree.hidden=!sheets;tree.scrollTop=top;
    const first=visible.find(v=>v.kind!=='sheet'||!kind&&navigationMatches(v,terms))||visible[0];
    highlightRow(nodes.has(preferred)?preferred:first?.key||'',scroll);
    status.textContent=query?hits.toLocaleString('en-US')+' matching '+(hits===1?'item':'items'):
      sheets.toLocaleString('en-US')+' '+(sheets===1?'sheet':'sheets')+'  ·  '+current().name;
    expand.disabled=collapse.disabled=!sheets||kind==='sheet';
  }
  function sync(){
    if(owner!==book._id){
      owner=book._id;expanded.clear();foldedMatches.clear();limits.clear();
      search.value='';type.value='';selected='';cursor='';active=null;
    }
    const changed=current()!==active||book.index!==lastIndex;
    if(changed){
      active=current();lastIndex=book.index;
      expanded.add(active.name);foldedMatches.delete(active.name);
      selected=cursor='sheet-'+book.index;
    }
    index=navigationIndex();refresh(cursor,changed);
  }
  function foldAll(open){
    for(const item of index)setOpen(item,open);
    refresh('sheet-'+book.index,true);
  }
  function setOpen(item,open){
    if(query){
      if(open)foldedMatches.delete(item.tab.name);else foldedMatches.add(item.tab.name);
    }else if(open)expanded.add(item.tab.name);else expanded.delete(item.tab.name);
  }
  function toggle(entry,open){
    setOpen(entry,open);refresh(entry.key,true);
  }
  function activate(entry){
    if(!entry)return;
    if(entry.kind==='more'){
      const count=limits.get(entry.tab.name)||100,at=visible.indexOf(entry);
      limits.set(entry.tab.name,count+100);refresh();highlightRow(visible[at].key,true);tree.focus({preventScroll:true});return;
    }
    try{
      if(entry.kind==='sheet'&&!entry.hidden)setOpen(entry,true);
      if(innerWidth<=740&&innerHeight<=600&&!entry.hidden)detach(true);
      visitNavigation(entry);
      if(entry.kind==='sheet'&&!entry.hidden)refresh(entry.key);
      selectItem(entry);highlightRow(entry.key,true);
    }catch(e){status.textContent=e.message;notice(e.message)}
  }
  function options(entry,anchor){
    highlightRow(entry.key,true);
    navigationMenu(entry,anchor||nodes.get(entry.key).firstChild,tree);
  }
  function reset(){
    search.value='';type.value='';limits.clear();foldedMatches.clear();refresh(selected,true);search.focus();
  }
  function filter(){
    limits.clear();foldedMatches.clear();tree.scrollTop=0;
    refresh('',true);
  }
  type.onchange=filter;search.oninput=filter;
  pane.onkeydown=e=>{
    if(e.isComposing)return;
    if(e.key==='Escape'){
      e.preventDefault();e.stopPropagation();
      if(query)reset();else detach(true);
      return;
    }
    const pos=visible.findIndex(v=>v.key===cursor),item=visible[pos];
    if(!item)return;
    if(e.target===search&&['ArrowDown','ArrowUp','Enter'].includes(e.key)){
      e.preventDefault();
      if(e.key==='Enter')activate(item);
      else{tree.focus({preventScroll:true});highlightRow(e.key==='ArrowUp'?visible.at(-1).key:cursor,true)}
      return;
    }
    if(e.target!==tree||e.ctrlKey||e.metaKey||e.altKey)return;
    const currentNode=nodes.get(cursor),open=currentNode.getAttribute('aria-expanded');
    const moves={ArrowDown:pos+1,ArrowUp:pos-1,Home:0,End:visible.length-1};
    if(Object.hasOwn(moves,e.key)){
      const dest=visible[moves[e.key]];if(dest)highlightRow(dest.key,true);
    }else if(e.key==='ArrowLeft'){
      if(open==='true')toggle(item,false);else highlightRow('sheet-'+item.i,true);
    }else if(e.key==='ArrowRight'){
      if(open==='false')toggle(item,true);else if(open==='true'&&visible[pos+1])highlightRow(visible[pos+1].key,true);
    }else if(e.key==='Enter'||e.key===' ')activate(item);
    else if(e.key==='ContextMenu'||e.shiftKey&&e.key==='F10')options(item);
    else if(e.key==='F2'||e.key==='Delete'){
      const action=navigationActions(item).find(([title])=>title===(e.key==='F2'?'Rename…':'Delete…'));
      if(action)attempt(action[1]);
    }else if(e.key.length===1){
      search.value=e.key;search.focus();filter();
    }else return;
    e.preventDefault();e.stopPropagation();
  };
  function focus(){
    if(!pane.isConnected)return;
    search.focus({preventScroll:true});search.select();
  }
  navigationPane={sync,detach,focus,reset,schedule:()=>{
    clearTimeout(timer);timer=setTimeout(()=>{if(pane.isConnected)sync()},80);
  }};
  host.append(pane);host.classList.add('navigation-open');$('toast').hidden=true;
  sync();layout();highlight();focus();
}
