"use strict";
function excelRuleColor(el,theme){
  if(!el)return;
  if(attr(el,'rgb'))return colorValue(theme,'#'+attr(el,'rgb').slice(-6));
  if(el.hasAttribute('theme'))return colorValue(theme,[+attr(el,'theme'),+attr(el,'tint')]);
}
function readDifferentialStyles(files,theme,checks){
  const styles=xmlPart(files,'xl/styles.xml',false);
  return childrenNamed(firstTag(styles,'dxfs'),'dxf').map(dxf=>{
    const font=child(dxf,'font'),fill=child(dxf,'fill');
    const has=name=>!!child(font,name)&&!['0','false','none'].includes(attr(child(font,name),'val'));
    return {checkbox:hasCheckStyle(dxf,checks,'DXFComplement')||undefined,numFmt:attr(child(dxf,'numFmt'),'formatCode')||undefined,font:{color:excelRuleColor(child(font,'color'),theme),b:has('b'),u:has('u'),i:has('i'),strike:has('strike')},
      fill:{color:excelRuleColor(firstTag(fill,'fgColor')||firstTag(fill,'bgColor'),theme)}};
  });
}
const ruleKinds={CellIs:'cellIs',Formula:'expression',Blanks:'containsBlanks',NotBlanks:'notContainsBlanks',Errors:'containsErrors',
  NotErrors:'notContainsErrors',TimePeriod:'timePeriod',DuplicateValues:'duplicateValues',UniqueValues:'uniqueValues',
  AboveAverage:'aboveAverage',BelowAverage:'aboveAverage',Top10:'top10',Bottom10:'top10',ColorScale:'colorScale',DataBar:'dataBar',IconSet:'iconSet'};
const textKinds={Contains:'containsText',NotContains:'notContainsText',BeginsWith:'beginsWith',EndsWith:'endsWith'};
const initialCap=s=>s[0]?.toUpperCase()+s.slice(1);
const initialLower=s=>s[0]?.toLowerCase()+s.slice(1);
function readCutoff(el){
  const key=initialCap(attr(el,'type')||'num'),value=attr(el,'val')||child(el,'f')?.textContent||'';
  if(['Min','Max','AutoMin','AutoMax'].includes(key))return key;
  if(key==='Formula'&&value)return {Formula:decodeFormula(value).slice(1)};
  if(['Num','Percentile','Percent'].includes(key)){
    if(Number.isFinite(+value))return {[key]:+value};
    // Some x14 producers store an expression for a percentage or rank.
    return {Formula:decodeFormula(value).slice(1),unit:key};
  }
  throw Error('Unknown conditional formatting threshold');
}
function readVisualRule(rule,base,extra,theme){
  const src=extra||base;
  const option=(key,fallback)=>attr(src,key)||attr(base,key)||fallback;
  const yes=(key,fallback=false)=>['1','true'].includes(option(key,fallback?'1':'0'));
  const color=(key,fallback)=>excelRuleColor(child(src,key)||child(base,key),theme)||fallback;
  const thresholds=childrenNamed(src,'cfvo').map(el=>({
    cfvo:readCutoff(el),is_strict:el.hasAttribute('gte')&&!flag(el,'gte')
  }));
  if(thresholds.length<2)throw Error('Missing conditional thresholds');
  if(rule.type==='ColorScale'){
    const colors=childrenNamed(src,'color');
    rule.thresholds=thresholds.map((t,j)=>({...t,color:excelRuleColor(colors[j],theme)||['#cf4336','#e7a43c','#118d67'][j]}));
    return;
  }
  rule.show_value=yes('showValue',true);
  if(rule.type==='DataBar'){
    const positive=color('fillColor',color('color','#138967')),negative=color('negativeFillColor','#ff0000');
    Object.assign(rule,{positive_color:positive,negative_color:negative,min:thresholds[0].cfvo,max:thresholds[1].cfvo,
      minLength:+option('minLength',10),maxLength:+option('maxLength',90),is_gradient:yes('gradient',true),
      axis:option('axisPosition','automatic'),direction:option('direction','context'),axisColor:color('axisColor','#000000'),
      sameNegative:yes('negativeBarColorSameAsPositive'),sameBorder:yes('negativeBarBorderColorSameAsPositive',true),
      border:yes('border'),positiveBorder:color('borderColor',positive),negativeBorder:color('negativeBorderColor',negative)});
    return;
  }
  rule.thresholds=thresholds;
  rule.family=option('iconSet','3TrafficLights1');
  if(!Object.hasOwn(iconFamilies,rule.family))throw Error('Unknown icon set');
  rule.reverse=yes('reverse');
  if(yes('custom'))rule.reverse=false;
  if(yes('custom'))rule.custom=childrenNamed(src,'cfIcon').map(icon=>({
    family:attr(icon,'iconSet')||'3TrafficLights1',index:+attr(icon,'iconId')
  }));
}
function importRules(xml,s,formats,theme,warnings){
  const rules=[],extended=Array.from(xml.getElementsByTagNameNS(nsExcel14,'cfRule'));
  // An x14 data bar augments the fallback with the same id. New icon sets
  // may exist only in x14 and carry their own priority and sqref.
  const byId=new Map(extended.map(cf=>[attr(cf,'id'),cf])),used=new Set();
  function read(cf,sqref){
    const id=firstTag(cf,'id')?.textContent,extra=id&&byId.get(id);
    if(extra)used.add(extra);
    const kind=attr(cf,'type'),text=Object.keys(textKinds).find(k=>textKinds[k]===kind);
    let type=text?'Text':Object.keys(ruleKinds).find(k=>ruleKinds[k]===kind);
    if(!type)throw Error('Unknown Excel format rule');
    if(kind==='aboveAverage'&&cf.hasAttribute('aboveAverage')&&!flag(cf,'aboveAverage'))type='BelowAverage';
    if(kind==='top10'&&flag(cf,'bottom'))type='Bottom10';
    const rule={type,stop_if_true:flag(cf,'stopIfTrue')};
    if(cf.hasAttribute('dxfId'))rule.format=formats[+attr(cf,'dxfId')];
    if(text){rule.operator=text;rule.value=attr(cf,'text')}
    if(type==='CellIs'||type==='Formula'){
      const fs=childrenNamed(cf,cf.namespaceURI===nsExcel14?'f':'formula').map(f=>decodeFormula(f.textContent).slice(1));
      rule.formula=fs[0]||'';
      if(type==='CellIs'){rule.operator=initialCap(attr(cf,'operator')||'equal');rule.formula2=fs[1]??null}
    }
    if(type==='TimePeriod')rule.period=Object.hasOwn(timePeriods,attr(cf,'timePeriod'))?attr(cf,'timePeriod'):'today';
    if(kind==='top10'){rule.rank=+attr(cf,'rank')||10;rule.percent=flag(cf,'percent')}
    if(kind==='aboveAverage'){rule.stdDev=+attr(cf,'stdDev');rule.equalAverage=flag(cf,'equalAverage')}
    if(['ColorScale','DataBar','IconSet'].includes(type))readVisualRule(rule,child(cf,kind),child(extra,kind),theme);
    const [range,...also]=sqref.trim().split(/\s+/).map(rangeOf);
    const entry={range,rule,priority:+attr(cf,'priority')};
    if(also.length)entry.also=also;
    rules.push(entry);
  }
  for(const item of childrenNamed(xml.documentElement,'conditionalFormatting')){
    for(const cf of childrenNamed(item,'cfRule')){
      try{read(cf,attr(item,'sqref'))}catch{warnings.add('some conditional formatting rules')}
    }
  }
  for(const cf of extended)if(!used.has(cf)){
    try{read(cf,child(cf.parentNode,'sqref')?.textContent)}catch{warnings.add('some extended conditional formatting rules')}
  }
  if(rules.length)s.rules=rules.sort((a,b)=>b.priority-a.priority).map(({priority,...entry})=>entry);
}
