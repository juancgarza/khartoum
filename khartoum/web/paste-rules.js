"use strict";
// Clipboard entries share a single snapshot of each rule. A data bar, rank
// or color scale is evaluated across the group of pasted cells as a whole.
function clipboardRules(s,bounds){
  const near=item=>overlap(item.range,bounds);
  const validations=(s.validations||[]).filter(near);
  const rules=(s.rules||[]).filter(e=>conditionalAreas(e).some(range=>overlap(range,bounds)));
  if(!validations.length&&!rules.length)return;
  const validation=structuredClone(validations),conditions=structuredClone(rules);
  let links=0;
  return c=>{
    c.validation=validation.findLast(v=>inRect(c.x,c.y,v.range));
    for(const rule of conditions)if(conditionalContains(rule,c.x,c.y)){
      if(++links>blockLimit*4)throw Error('Copy fewer conditional formats at once.');
      (c.conditions??=[]).push(rule);
    }
  };
}
// Remove only the overwritten portion. Unaffected pieces keep the original
// comparisons, adjusted to their new top left cell.
function excludePasteAreas(ranges,cuts){
  let pieces=ranges;
  for(const cut of cuts){
    const next=[];
    for(const p of pieces){
      if(!overlap(p,cut)){next.push(p);continue}
      const [l,t,r,d]=p,[x,y,u,v]=cut;
      const first=Math.max(t,y),last=Math.min(d,v);
      if(t<y)next.push([l,t,r,y-1]);
      if(l<x)next.push([l,first,x-1,last]);
      if(r>u)next.push([u+1,first,r,last]);
      if(d>v)next.push([l,v+1,r,d]);
    }
    if(next.length>4096)throw Error('Paste into fewer separate ranges at a time.');
    pieces=next;
  }
  return pieces;
}
function movedCondition(entry,areas){
  const [range,...also]=areas,copy=structuredClone(entry);
  for(const key of ['formula','formula2'])if(copy.rule[key])
    copy.rule[key]=validationFormula(entry,copy.rule[key],...range);
  for(const z of conditionLimits(copy.rule))if(z?.Formula)
    z.Formula=validationFormula(entry,z.Formula,...range);
  copy.range=range;
  if(also.length)copy.also=also;else delete copy.also;
  return copy;
}
function pasteRules(items,kind,merge=false){
  const s=current(),validation=kind==='validation',key=validation?'validations':'rules';
  const old=s[key]||[],mappings=new Map(),next=[];
  const add=(v,id)=>{
    if(!mappings.has(v))mappings.set(v,[]);
    mappings.get(v).push(id);
  };
  for(const {x,y,c} of items){
    const id=selectionKey(x,y);
    if(validation){
      if(c.validation)add(c.validation,id);
      const style=s.styles[ref(x,y)];
      if(style?.choices)delete style.choices;
      if(c.style.choices&&!c.validation)(s.styles[ref(x,y)]??={}).choices=c.style.choices.slice();
    }else for(const rule of c.conditions||[])add(rule,id);
  }
  if(!old.length&&!mappings.size)return;
  function areas(ids){
    const ranges=describeAreas(ids,4096);
    if(!ranges)throw Error('The paste would create too many separate rules.');
    return ranges;
  }
  const cuts=merge||!old.length?[]:areas(items.map(({x,y})=>selectionKey(x,y)));
  for(const entry of old){
    const orig=validation?[entry.range]:conditionalAreas(entry);
    if(!cuts.length||!orig.some(range=>cuts.some(cut=>overlap(range,cut)))){next.push(entry);continue}
    const keep=excludePasteAreas(orig,cuts);
    if(!keep.length)continue;
    if(validation)for(const region of keep)next.push(movedValidation(entry,region));
    else next.push(movedCondition(entry,keep));
  }
  for(const [entry,ids] of mappings){
    const ranges=areas(ids);
    if(validation)for(const r of ranges)next.push(movedValidation(entry,r));
    else next.push(movedCondition(entry,ranges));
  }
  if(next.length>Math.max(8192,old.length))throw Error('Choose fewer rules to paste.');
  s[key]=next;
  if(validation)validationMarkers.delete(s);
}
