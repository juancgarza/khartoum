"use strict";
// Only self-contained calls can reuse Excel's saved price observations.
// A formula with a reference, TODAY(), a name or a nested expression
// always needs a live worksheet source. Do not infer a different ticker,
// period, column ordering or date range from a nearby spill.
function priceShape(source){
  if(typeof source!=='string'||source.length>512||!/^=STOCKHISTORY\([^()]*\)$/i.test(source))return null;
  const args=source.slice(14,-1).split(',').map(a=>a.trim());
  if(args.length<2||args.length>11||!/^"[\w. /:^-]{1,96}"$/.test(args[0]))return null;
  const date=s=>/^(?:\d{1,7}|"\d{4}-\d\d-\d\d")$/.test(s);
  if(!date(args[1])||args[2]&&!date(args[2])||args.slice(3,5).some(s=>s&&!/^[0-2]$/.test(s)))return null;
  if(args.slice(5).some(s=>!/^[0-5]$/.test(s)))return null;
  return {width:args.length>5?args.length-5:2,headers:args[4]?+args[4]:1};
}
function checkPrices(target){
  if(target.savedPrices==null)return;
  const invalid=()=>{throw Error('Invalid saved price data.')};
  if(!Array.isArray(target.savedPrices)||target.savedPrices.length>512)invalid();
  const seen=new Set();
  let size=0;
  for(const item of target.savedPrices){
    const shape=priceShape(item?.source);
    if(!shape||shape.width!==item.width||seen.has(item.source)||!Array.isArray(item.data)||
      !item.data.length||item.data.length%item.width||(size+=item.data.length)>blockLimit||
      item.data.length+shape.headers*shape.width>blockLimit||!item.data.every(Number.isFinite))invalid();
    seen.add(item.source);
  }
}
function readPrices(s,snapshots,pending){
  for(const {source,area:[l,t,r,b],first} of pending){
    const shape=priceShape(source);
    if(!shape||r-l+1!==shape.width||b<t+shape.headers||snapshots.conflicts.has(source))continue;
    const size=(b-t+1)*shape.width;
    if(snapshots.used+size>blockLimit||snapshots.saved.size>=512)continue;
    snapshots.used+=size;
    const data=[];
    for(let y=t+shape.headers;y<=b;y++)for(let x=l;x<=r;x++){
      const value=x===l&&y===t?first:s.rows[y]?.[x];
      if(value&&numeric(value)&&Number.isFinite(+value))data.push(+value);
    }
    if(data.length!==size-shape.headers*shape.width)continue;
    const previous=snapshots.saved.get(source);
    if(previous&&(data.length!==previous.data.length||data.some((v,i)=>v!==previous.data[i]))){
      snapshots.conflicts.add(source);
      snapshots.saved.delete(source);
      continue;
    }
    snapshots.saved.set(source,{source,width:shape.width,data});
  }
}
function forgetPrices(){
  change(()=>{delete book.savedPrices});
}
