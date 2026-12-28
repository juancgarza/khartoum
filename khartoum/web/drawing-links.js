"use strict";
// Object hyperlinks are separate from the cell reference that supplies the
// caption. They use the same destinations and explicit gesture as a cell.
function validDrawingLink(link){
  return linkAllowed(link)&&(link.type==='External'?link.target.length<=8192:!!link.location)&&
    (link.tooltip==null||typeof link.tooltip==='string'&&link.tooltip.length<=1024);
}
function readDrawingLink(p,nv,rels,warnings){
  const h=child(nv,'hlinkClick');if(!h)return;
  const rel=rels.get(relAttr(h));
  if(rel?.type==='hyperlink'&&rel.external&&!attr(h,'action')){
    const link=rel.target.startsWith('#')?{type:'Internal',location:rel.target.slice(1)}:{type:'External',target:rel.target};
    const tip=attr(h,'tooltip');
    if(tip)link.tooltip=tip.slice(0,1024);
    if(validDrawingLink(link)){p.hyperlink=link;return}
  }
  warnings.add('unsupported drawing hyperlinks or actions');
}
function writeDrawingLink(p,nv,rels){
  const link=p.hyperlink;
  if(!validDrawingLink(link))return;
  const id=addRelationship({rels},'hyperlink',link.type==='Internal'?'#'+link.location:link.target,true);
  drawNode(nv,'a:hlinkClick',{'r:id':id,tooltip:link.tooltip||null});
}
function bindDrawingLink(el,p,menu){
  const link=p.hyperlink;
  if(!validDrawingLink(link))return;
  const dest=link.type==='Internal'?'#'+link.location:link.target;
  const desc=(link.tooltip?link.tooltip+'\n':'')+'Ctrl+click or ⌘+click to open '+dest;
  el.title=desc;
  const body=el.querySelector('.shape-content');if(body)body.title=desc;
  el.setAttribute('aria-keyshortcuts','Control+Enter Meta+Enter');
  const show=()=>followLink(link);
  if(menu){
    const b=button('Open link','Link',show);b.title='Open '+dest;menu.prepend(b);
  }
  const go=e=>{e.preventDefault();e.stopPropagation();attempt(show)};
  el.addEventListener('pointerdown',e=>{
    if(e.button===0&&cmdKey(e)&&!e.target.closest('button,.object-size,.object-grip'))go(e);
  },true);
  el.addEventListener('keydown',e=>{if(e.target===el&&e.key==='Enter'&&cmdKey(e))go(e)},true);
}
function drawingLinkEditor(prior){
  const pane=element('details','drawing-link'),url=textInput('Object hyperlink',prior?.target||(prior?'#'+prior.location:'')),
    tip=textInput('Link tooltip',prior?.tooltip||'');
  url.maxLength=8192;tip.maxLength=1024;
  pane.append(element('summary','','Hyperlink'+(prior?' · linked':'')),labelled('URL or #Sheet!A1',[url]),
    labelled('ScreenTip',[tip]),element('small','','Open with Ctrl+click or ⌘+click. Leave the URL empty to remove the link.'));
  return {pane,apply(p){
    const target=url.value.trim();
    if(!target){delete p.hyperlink;return}
    const link=target[0]==='#'?{type:'Internal',location:target.slice(1)}:{type:'External',target};
    if(tip.value.trim())link.tooltip=tip.value.trim();
    if(!validDrawingLink(link))throw Error('Use http, https, mailto or #Sheet!A1 for the hyperlink.');
    if(link.type==='Internal'&&link.location!==prior?.location)sourceArea(link.location);
    p.hyperlink=link;
  }};
}
