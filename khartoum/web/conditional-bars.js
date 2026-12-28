"use strict";
// The position of zero and the range of lengths are separate. With a
// centered axis each sign has half of the available width. Without an
// axis all bars start from the same edge and show magnitude.
function conditionalBar(rule,stats,n){
  const min=thresholdValue(rule.min||'AutoMin',stats),max=thresholdValue(rule.max||'AutoMax',stats);
  const axis=rule.axis||'automatic',rtl=rule.direction==='rightToLeft',noAxis=axis==='none';
  const clamp=x=>Math.max(0,Math.min(1,x));
  const zero=noAxis?0:axis==='middle'?.5:min===max?0:clamp(-min/(max-min));
  const negative=n<0;
  let span=1,fraction=0;
  if(noAxis)fraction=clamp(Math.abs(n)/(Math.max(Math.abs(min),Math.abs(max))||1));
  else if(min>=0&&axis!=='middle')fraction=min===max?Number(n>0):clamp((n-min)/(max-min));
  else if(max<=0&&axis!=='middle')fraction=min===max?Number(n<0):clamp((max-n)/(max-min));
  else{
    span=negative?zero:1-zero;
    fraction=clamp(negative?n/Math.min(-Number.MIN_VALUE,min):n/Math.max(Number.MIN_VALUE,max));
  }
  const minLength=(rule.minLength??0)/100,maxLength=(rule.maxLength??100)/100;
  const direction=negative&&!noAxis?-1:1;
  const edge=clamp(zero+direction*span*(minLength+fraction*(maxLength-minLength)));
  const flip=value=>(rtl?1-value:value)*100;
  const from=flip(zero),to=flip(edge),left=Math.min(from,to),right=Math.max(from,to);
  const positive=rule.positive_color||'#167d61',negativeColor=rule.negative_color||'#c53949';
  const shade=negative&&!rule.sameNegative?negativeColor:positive;
  const border=negative&&!rule.sameBorder?rule.negativeBorder||shade:rule.positiveBorder||positive;
  const tint='color-mix(in srgb,'+shade+' '+(rule.show_value===false?94:57)+'%,transparent)';
  const end=rule.is_gradient?'color-mix(in srgb,'+shade+' 10%,transparent)':tint;
  const low=left+'%',high=right+'%',layers=[];
  if(from>0&&from<100)layers.push('linear-gradient(to right,transparent calc('+from+'% - .5px), '+
    (rule.axisColor||'#737888')+' calc('+from+'% - .5px) calc('+from+'% + .5px), transparent calc('+from+'% + .5px))');
  layers.push('linear-gradient(to right,transparent '+low+', '+(from<to?tint:end)+' '+low+', '+
    (from<to?end:tint)+' '+high+', transparent '+high+')');
  return {bar:layers.join(','),barEdge:rule.border&&left<right?{low,width:(right-left)+'%',border}:null};
}
function paintConditional(td,st){
  if(st.symbol){
    const graphic=conditionalIcon(st.symbol);
    if(graphic){
      td.classList.add('with-rule-icon');
      if(st.hideValue)td.classList.add('icon-only');
      td.prepend(graphic);
    }
  }
  if(st.barEdge){
    const edge=element('i','rule-border');
    Object.assign(edge.style,{left:st.barEdge.low,width:st.barEdge.width,borderColor:st.barEdge.border});
    td.prepend(edge);
  }
}
