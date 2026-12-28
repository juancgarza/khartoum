"use strict";
const tabPositions=new WeakMap();
function rememberTab(){
  const position=!current().chartSheet&&gridState.x&&(!activeAreas()||activeAreas().rectangles)?viewPosition():undefined;
  tabPositions.set(current(),{a:{...a},b:{...b},areas:activeAreas(),position,left:view.scrollLeft,top:view.scrollTop});
}
function switchTo(i,keepGroup=false){
  if(!book.sheets[i]||book.sheets[i].hidden)throw Error('Unhide that sheet before opening it.');
  const group=groupedSheets();
  const keep=group.includes(i)&&(keepGroup||book.index===i||group.length<groupableSheets().length);
  const block=keep?activeBlock():null;
  if(book.index!==i)rememberTab();
  const grouped=keep?tabPositions.get(current()):null;
  if(!keep)delete book.selectedSheets;
  book.index=i;
  const prior=grouped||tabPositions.get(current());
  a=prior?{...prior.a}:initialGridPoint(current());b=prior?{...prior.b}:{...a};bindAreas(prior?.areas);bindBlock(block);
  view.scrollTo(0,0);rows=400;cols=32;resetValues(false);render();
  if(prior){
    if(prior.restore)restoreViewPosition(prior.position);
    else{view.scrollTo(prior.left,prior.top);showWindow()}
  }
  $('tabs').querySelector('.on')?.scrollIntoView({block:'nearest',inline:'nearest'});
  save();focusGrid();
}
function showAllSheets(el){
  popup(el,book.sheets.flatMap((s,i)=>s.hidden==='veryHidden'?[]:[[s.hidden?'Unhide '+s.name:s.name,()=>{
    if(s.hidden)change(()=>delete s.hidden,true);
    switchTo(i);
  },s.hidden?'EyeOff':'Sheet']]));
}
function hideSheet(i){
  const target=book.sheets.findIndex((s,k)=>k!==i&&!s.hidden);
  if(target===-1)throw Error('Keep at least one visible worksheet.');
  rememberTab();
  change(()=>{
    book.sheets[i].hidden='hidden';
    book.index=target;a={x:0,y:0};b={...a};view.scrollTo(0,0);
  });
}
function moveSheet(i,j){
  if(i===j||j<0||j>=book.sheets.length)return;
  change(()=>{
    const selected=current(),tabs=book.sheets.map(s=>s.name);
    rewriteBook(v=>adjustMovedEndpoint(v,tabs,i,j));
    const scoped=(book.names||[]).map(n=>n.scope==null?null:book.sheets[n.scope]);
    const tab=book.sheets.splice(i,1)[0];book.sheets.splice(j,0,tab);
    scoped.forEach((s,k)=>{if(s)book.names[k].scope=book.sheets.indexOf(s)});
    book.index=book.sheets.indexOf(selected);
  });
}
function tabButton(s,i){
  const btn=button(s.name,'',()=>{});
  btn.onclick=e=>attempt(()=>chooseSheetTab(i,btn,e));
  btn.append(s.name);btn.dataset.sheet=i;
  bindTab(btn,i);
  if(formulaHome?.span&&i>=formulaHome.span[0]&&i<=formulaHome.span[1])btn.classList.add("span-tab");
  if(i===book.index){
    btn.classList.add("on");btn.setAttribute("aria-current","true");
    btn.insertAdjacentHTML("beforeend",icon("ChevronDown"));
  }
  if(s.tabColor)btn.style.setProperty("--tab-color",s.tabColor);
  return btn;
}
function bindTab(btn,i){
  if(book.sheets[i].chartSheet){btn.classList.add('chart-tab');btn.title=book.sheets[i].name+' · Chart sheet'}
  btn.onpointerdown=e=>visitForFormula(e,i);
  btn.oncontextmenu=e=>{
    e.preventDefault();if(i!==book.index)switchTo(i,true);
    tabMenu({getBoundingClientRect:()=>({left:e.clientX,top:e.clientY,bottom:e.clientY})},i);
  };
  btn.draggable=true;
  btn.ondragstart=e=>{
    e.dataTransfer.setData('application/x-khartoum-sheet',String(i));e.dataTransfer.effectAllowed='move';
  };
  btn.ondragover=e=>{
    if(!e.dataTransfer.types.includes('application/x-khartoum-sheet'))return;
    e.preventDefault();btn.classList.add('over');
  };
  btn.ondragleave=()=>btn.classList.remove('over');
  btn.ondrop=e=>{
    e.preventDefault();btn.classList.remove('over');
    const from=e.dataTransfer.getData('application/x-khartoum-sheet');
    if(/^\d+$/.test(from)&&book.sheets[+from])attempt(()=>moveSheet(+from,i));
  };
}
function tabOptions(el,i){
  return [
    ['Tab color…',()=>popup(el,['#158568','#69bc9f','#4e81c0','#854fb1','#d3676b','#df963f','#716a58','#000000'].map(color=>[color,()=>change(()=>current().tabColor=color,true)]),true),'Palette'],
    ...(current().tabColor?[['Reset tab color',()=>change(()=>delete current().tabColor,true)]]:[]),
    ...(i?[['Move left',()=>moveSheet(i,i-1),'ArrowLeft']]:[]),
    ...(i<book.sheets.length-1?[['Move right',()=>moveSheet(i,i+1),'ArrowRight']]:[]),
    ...(book.sheets.some((s,k)=>k!==i&&!s.hidden)?[['Hide sheet',()=>hideSheet(i),'EyeOff']]:[])
  ];
}
function linkAt(x,y){
  const saved=current().links?.[ref(x,y)];
  if(saved)return saved;
  if(/^=\s*HYPERLINK\s*\(/i.test(raw(x,y)))return model.getCell(book.index,y+1,x+1)?.link;
}
function followLink(link){
  if(!linkAllowed(link))throw Error('Only links to worksheet cells, web pages and email addresses are enabled.');
  if(link.type==='Internal'){
    goTo(link.location.replace(/^#/,''));focusGrid();return;
  }
  const a=element('a');a.href=link.target;a.target='_blank';a.rel='noreferrer noopener';a.click();
}
function editLink(){
  const x=a.x,y=a.y,id=ref(x,y),s=current(),prior=s.links?.[id];
  const url=textInput('Link destination',prior?.target||(prior?'#'+prior.location:''));
  const text=textInput('Label',raw(x,y));
  const p=panel('Link on '+id,'Apply',()=>{
    const target=url.value.trim();
    const link=target.startsWith('#')?{type:'Internal',location:target.slice(1)}:{type:'External',target};
    if(!linkAllowed(link))throw Error('Enter an https:// or http:// URL, a mailto: address or #Sheet!A1.');
    if(link.type==='Internal')sourceArea(link.location);
    change(()=>{set(x,y,text.value||target);(s.links??={})[id]=link});
  });
  if(prior)p.footer.prepend(action('Remove link',()=>{change(()=>delete s.links[id],true);p.dialog.close()}));
  p.content.append(labelled('Label or formula',[text]),labelled('URL or #Sheet!A1',[url]),element('p','','Use Ctrl+click or ⌘+click to open a link.'));
  p.open(url);
}
function linkInCell(td,x,y){
  const link=linkAt(x,y);
  if(!linkAllowed(link))return;
  td.classList.add('linked');
  const dest=link.target||'#'+link.location;
  td.title=(link.tooltip?link.tooltip+'\n':'')+'Ctrl+click to open '+dest;
}
function setLink(x,y,link){
  const s=current(),id=ref(x,y);
  if(link)(s.links??={})[id]=structuredClone(link);else if(s.links)delete s.links[id];
}
