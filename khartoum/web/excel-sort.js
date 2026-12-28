"use strict";
// sortState can be a child of a worksheet, AutoFilter or structured table.
// Its key ranges are absolute coordinates of the data (header excluded).
function readSortState(owner,root,auto,formats,warnings){
  const sheet=child(root,'sortState'),filter=child(auto,'sortState');
  if(sheet&&filter){
    const extra={};
    readSortState(extra,null,auto,formats,warnings);
    if(extra.sortState)owner.filterSort=extra.sortState;
  }
  const node=sheet||filter;
  if(!node)return;
  const keys=[];
  try{
    const range=pageRange(attr(node,'ref')),across=flag(node,'columnSort');
    for(const order of childrenNamed(node,'sortCondition')){
      const by=attr(order,'sortBy')||'value';
      const key={range:pageRange(attr(order,'ref')),order:flag(order,'descending')?-1:1,by};
      if(order.hasAttribute('customList'))key.list=attr(order,'customList');
      if(by==='cellColor'||by==='fontColor'){
        const fmt=formats[+attr(order,'dxfId')];
        key.color=by==='cellColor'?fmt?.fill?.color:fmt?.font?.color;
        if(!key.color)throw Error();
      }
      if(by==='icon')key.icon={family:attr(order,'iconSet'),index:+attr(order,'iconId')};
      keys.push(key);
    }
    if(!keys.length)return;
    const state={range,keys,across,sensitive:flag(node,'caseSensitive')};
    if(node.parentNode===auto)state.inFilter=true;
    if(attr(node,'sortMethod'))state.method=attr(node,'sortMethod');
    validateSortState(state);owner.sortState=state;
  }catch{warnings.add('A saved sort could not be loaded.')}
}
function writeSortState(owner,root,auto,styles){
  if(owner.filterSort&&auto)writeSortState({sortState:owner.filterSort},root,auto,styles);
  const o=owner.sortState;
  if(!o)return;
  const address=([l,t,r,d])=>l===0&&r===maxCols-1?(t+1)+':'+(d+1):t===0&&d===maxRows-1?col(l)+':'+col(r):selectionAddress([l,t,r,d]);
  const opts={ref:address(o.range),columnSort:o.across?1:null,caseSensitive:o.sensitive?1:null,sortMethod:o.method};
  const parent=o.inFilter&&auto?auto:root;
  const state=parent.localName==='worksheet'?sheetTag(root.ownerDocument,'sortState',opts):xmlChild(parent,'sortState',opts);
  for(const key of o.keys){
    const format=key.by==='cellColor'?{fill:{color:key.color}}:key.by==='fontColor'?{font:{color:key.color}}:null;
    xmlChild(state,'sortCondition',{ref:address(key.range),descending:key.order===-1?1:null,
      sortBy:key.by==='value'?null:key.by,customList:key.list,dxfId:styles.differential(format),
      iconSet:key.icon?.family,iconId:key.icon?.index});
  }
}
function validateSortState(o){
  if(!o)return;
  const valid=ok=>{if(!ok)throw Error('Invalid saved sort order.')};
  function check(area){
    valid(Array.isArray(area)&&area.length===4);
    safeArea(...area,Number.MAX_SAFE_INTEGER);
  }
  check(o.range);
  valid(Array.isArray(o.keys)&&o.keys.length>0&&o.keys.length<=64);
  for(const key of o.keys){
    check(key.range);
    valid([1,-1].includes(key.order)&&['value','cellColor','fontColor','icon'].includes(key.by));
    if(key.list!=null)valid(typeof key.list==='string'&&key.list.length<=32767);
    if(key.by==='icon')valid(typeof key.icon?.family==='string'&&Number.isInteger(key.icon.index)&&key.icon.index>=0&&key.icon.index<5);
    if(key.by.endsWith('Color'))valid(/^#[a-f\d]{6}$/i.test(key.color));
  }
}
function shiftSortState(owner,shiftRange,horizontal){
  for(const key of ['sortState','filterSort'])shiftOneSort(owner,key,range=>{
    const j=horizontal?0:1;
    return range[j]===0&&range[j+2]===(horizontal?maxCols:maxRows)-1?range:shiftRange(range);
  });
}
function shiftOneSort(owner,key,shiftRange){
  const o=owner[key];
  if(!o)return;
  o.range=shiftRange(o.range);
  o.keys=o.keys.map(k=>({...k,range:shiftRange(k.range)})).filter(k=>k.range);
  if(!o.range||!o.keys.length)delete owner[key];
}
function resizeSortState(t){
  const o=t.sortState;
  if(!o)return;
  o.range=tableBody(t);
  const [l,top,r,d]=o.range;
  o.keys=o.keys.filter(key=>key.range[0]>=l&&key.range[0]<=r);
  if(!o.keys.length||o.across){delete t.sortState;return}
  for(const key of o.keys)key.range=[key.range[0],top,key.range[0],d];
}
