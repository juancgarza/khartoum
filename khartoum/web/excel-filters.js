"use strict";
function parseFilterTest(el){
  const type=attr(el,'operator')||'equal';
  const op=Object.keys(filterPairs).find(key=>filterPairs[key]===type);
  if(!op)return null;
  const text=readExcelString(attr(el,'val'));
  if(op!=='eq'&&op!=='ne')return {op,text};
  const equal=op==='eq';
  if(!text)return {op:equal?'empty':'filled',text};
  const pattern=text.replace(/~[~*?]/g,'_'),plain=s=>s.replace(/~([~*?])/g,'$1');
  if(/^\*[^?*]*\*$/.test(pattern))return {op:equal?'contains':'not',text:plain(text.slice(1,-1))};
  if(equal&&/^[^?*]+\*$/.test(pattern))return {op:'begins',text:plain(text.slice(0,-1))};
  if(equal&&/^\*[^?*]+$/.test(pattern))return {op:'ends',text:plain(text.slice(1))};
  if(/[?*]/.test(pattern))return {op:equal?'matches':'rejects',text};
  return {op,text:plain(text)};
}
function readFilterRules(node,range,warnings,formats){
  const rules=[];
  const unsupported=()=>warnings.add('some Excel filter criteria');
  for(const col of childrenNamed(node,'filterColumn')){
    const x=range[0]+Number(attr(col,'colId'));
    if(!Number.isInteger(x)||x<range[0]||x>range[2]){unsupported();continue}
    const list=child(col,'filters'),test=child(col,'customFilters'),rank=child(col,'top10');
    const dynamic=child(col,'dynamicFilter'),visual=child(col,'colorFilter'),icon=child(col,'iconFilter');
    if(list){
      const include=childrenNamed(list,'filter').map(el=>readExcelString(attr(el,'val')));
      if(flag(list,'blank'))include.push('');
      const dates=[];
      for(const part of childrenNamed(list,'dateGroupItem')){
        const count=dateGroupParts.indexOf(attr(part,'dateTimeGrouping'))+1;
        if(count)dates.push(dateGroupParts.slice(0,count).map(k=>+attr(part,k)));
      }
      if(include.length||dates.length)rules.push({x,include,...(dates.length?{dates}:{})});
      continue;
    }
    if(test){
      const custom=childrenNamed(test,'customFilter').map(parseFilterTest);
      if(custom.length>0&&custom.length<=2&&custom.every(Boolean)){
        const rule={x,...custom[0]};
        if(custom[1]){rule.other=custom[1];rule.or=!flag(test,'and')}
        rules.push(rule);continue;
      }
    }
    if(rank){
      const top=!rank.hasAttribute('top')||flag(rank,'top');
      rules.push({x,op:(top?'top':'bottom')+(flag(rank,'percent')?'Percent':''),text:attr(rank,'val')||'10'});continue;
    }
    if(dynamic){
      const op=attr(dynamic,'type');
      if(['aboveAverage','belowAverage'].includes(op)){rules.push({x,op});continue}
      if(Object.hasOwn(dynamicDateLabels,op)){rules.push({x,op:'dynamic',period:op});continue}
    }
    if(visual){
      const fmt=formats[+attr(visual,'dxfId')],bg=!visual.hasAttribute('cellColor')||flag(visual,'cellColor');
      const color=bg?fmt?.fill?.color:fmt?.font?.color;
      if(color){rules.push({x,op:bg?'cellColor':'fontColor',color});continue}
    }
    if(icon&&Object.hasOwn(iconFamilies,attr(icon,'iconSet'))){
      rules.push({x,op:'icon',icon:{family:attr(icon,'iconSet'),index:+attr(icon,'iconId')}});continue;
    }
    if(col.childElementCount)unsupported();
  }
  return rules;
}
function writeFilterTest(parent,rule){
  const operator=filterPairs[rule.op]||(['not','rejects','filled'].includes(rule.op)?'notEqual':'equal');
  const raw=String(rule.text??''),text=raw.replace(/[~?*]/g,'~$&');
  let value=text;
  if(['matches','rejects'].includes(rule.op))value=raw;
  else if(['filled','empty'].includes(rule.op))value='';
  else if(!rule.op||['contains','not'].includes(rule.op))value='*'+text+'*';
  else if(rule.op==='begins')value=text+'*';
  else if(rule.op==='ends')value='*'+text;
  xmlChild(parent,'customFilter',{operator,val:escapeExcelText(value)});
}
function writeFilterColumns(node,range,rules,styles){
  for(const rule of rules){
    const colId=rule.x-range[0];if(colId<0||rule.x>range[2])continue;
    const column=xmlChild(node,'filterColumn',{colId});
    const {op}=rule;
    if(rule.include||rule.dates||op==='empty'&&!rule.other){
      const values=rule.include||(op==='empty'?['']:[]),filters=xmlChild(column,'filters',{blank:values.includes('')?1:null});
      for(const value of values)if(value!=='')xmlChild(filters,'filter',{val:escapeExcelText(value)});
      for(const parts of rule.dates||[]){
        const attrs=Object.fromEntries(parts.map((n,i)=>[dateGroupParts[i],n]));
        xmlChild(filters,'dateGroupItem',{...attrs,dateTimeGrouping:dateGroupParts[parts.length-1]});
      }
    }else if(filterRanks.includes(op)){
      xmlChild(column,'top10',{top:Number(op.startsWith('top')),percent:Number(op.endsWith('Percent')),val:rule.text});
    }else if(['dynamic','aboveAverage','belowAverage'].includes(op)){
      xmlChild(column,'dynamicFilter',{type:op==='dynamic'?rule.period:op});
    }else if(op==='icon'){
      xmlChild(column,'iconFilter',{iconSet:rule.icon.family,iconId:rule.icon.index});
    }else if(['cellColor','fontColor'].includes(op)){
      const bg=op==='cellColor',dxfId=styles.differential(bg?{fill:{color:rule.color}}:{font:{color:rule.color}});
      xmlChild(column,'colorFilter',{dxfId,cellColor:+bg});
    }else{
      const tests=xmlChild(column,'customFilters',{and:rule.other?+!rule.or:null});
      writeFilterTest(tests,rule);if(rule.other)writeFilterTest(tests,rule.other);
    }
  }
}
