"use strict";
function writeCutoff(node,{cfvo,is_strict},extended){
  let [tag,val]=typeof cfvo==='string'?[cfvo]:Object.entries(cfvo)[0];
  if(!extended&&(tag==='AutoMin'||tag==='AutoMax'))tag=tag.slice(4);
  if(tag==='Formula'){
    val=encodeFormula(val.replace(/^=/,''));
    if(cfvo.unit)tag=cfvo.unit;
  }
  const attrs={type:initialLower(tag),gte:is_strict?0:null};
  if(!extended){xmlChild(node,'cfvo',{...attrs,val});return}
  const el=excel14Child(node,'cfvo',attrs);
  if(val!=null)excel14Child(el,'xm:f',{},val);
}
function writeBar(entry,extra,rule,id){
  const attrs={showValue:rule.show_value===false?0:null,minLength:rule.minLength??0,maxLength:rule.maxLength??100};
  const bar=xmlChild(entry,'dataBar',attrs);
  const positive=rule.positive_color||'#167d61',negative=rule.negative_color||'#c53949';
  const xbar=excel14Child(extra,'dataBar',{...attrs,border:rule.border?1:0,gradient:rule.is_gradient?1:0,
    direction:rule.direction,negativeBarColorSameAsPositive:rule.sameNegative?1:0,
    negativeBarBorderColorSameAsPositive:rule.sameBorder||!rule.border?1:0,axisPosition:rule.axis});
  for(const cfvo of conditionLimits(rule)){
    writeCutoff(bar,{cfvo},false);
    writeCutoff(xbar,{cfvo},true);
  }
  xmlChild(bar,'color',{rgb:excelRGB(positive)});
  const ext=xmlChild(xmlChild(entry,'extLst'),'ext',{uri:'{B025F937-C7B1-47D3-B67F-A62EFF666E3E}'});
  excel14Child(ext,'id',{},id);
  const paint=(name,value)=>excel14Child(xbar,name,{rgb:excelRGB(value)});
  if(rule.border)paint('borderColor',rule.positiveBorder||positive);
  if(!rule.sameNegative)paint('negativeFillColor',negative);
  if(rule.border&&!rule.sameBorder)paint('negativeBorderColor',rule.negativeBorder||negative);
  if(rule.axis!=='none')paint('axisColor',rule.axisColor||'#000000');
}
function writeIconSet(entry,rule,extended){
  const attrs={iconSet:rule.family||'3TrafficLights1',showValue:rule.show_value===false?0:null,
    reverse:rule.reverse&&!rule.custom?1:null,custom:rule.custom?1:null};
  const node=(extended?excel14Child:xmlChild)(entry,'iconSet',attrs);
  for(const t of rule.thresholds)writeCutoff(node,t,extended);
  if(rule.custom)for(const icon of rule.custom)excel14Child(node,'cfIcon',{iconSet:icon.family,iconId:icon.index});
}
function ruleExpressions(rule,addr){
  if(rule.type==='Text'){
    const text='"'+rule.value.replaceAll('"','""')+'"';
    const test='ISERROR(SEARCH('+text+','+addr+'))';
    if(rule.operator==='Contains')return ['NOT('+test+')'];
    if(rule.operator==='NotContains')return [test];
    return [(rule.operator==='BeginsWith'?'LEFT':'RIGHT')+'('+addr+',LEN('+text+'))='+text];
  }
  if(rule.type==='Errors')return ['ISERROR('+addr+')'];
  if(rule.type==='NotErrors')return ['NOT(ISERROR('+addr+'))'];
  if(rule.type==='Blanks'||rule.type==='NotBlanks')return ['LEN(TRIM('+addr+'))'+(rule.type==='Blanks'?'=':'>')+'0'];
  if(rule.type==='TimePeriod')return [periodFormula(addr,rule.period)];
  return [rule.formula,rule.formula2].filter(v=>v!=null).map(encodeFormula);
}
function writeExcelRules({s,xml,styles,i}){
  let next=s.rules?.length||0,root;
  for(const item of s.rules||[]){
    const {range,rule}=item,kind=rule.type==='Text'?textKinds[rule.operator]:ruleKinds[rule.type];
    if(!kind)continue;
    const priority=next--,sqref=conditionalAreas(item).map(selectionAddress).join(' ');
    const id='{00000000-0000-4000-8000-'+String(i*1000000+priority).padStart(12,'0')+'}';
    function extendedRule(hasFallback){
      root??=excel14Root(xml,'{78C0D931-6437-407d-A8EE-F0AAD7539E65}','conditionalFormattings');
      const group=excel14Child(root,'conditionalFormatting');
      const cf=excel14Child(group,'cfRule',{type:kind,id,priority:hasFallback?null:priority});
      excel14Child(group,'xm:sqref',{},sqref);
      return cf;
    }
    if(kind==='iconSet'&&(newIconFamilies.has(rule.family)||rule.custom)){
      writeIconSet(extendedRule(false),rule,true);
      continue;
    }
    const attributes={type:kind,priority,dxfId:styles.differential(rule.format),stopIfTrue:rule.stop_if_true?1:null};
    if(kind==='cellIs')attributes.operator=initialLower(rule.operator);
    if(rule.type==='Text'){
      attributes.operator=rule.operator==='NotContains'?'notContains':kind;
      attributes.text=rule.value;
    }
    if(kind==='top10')Object.assign(attributes,{rank:rule.rank,percent:rule.percent?1:0,bottom:rule.type==='Bottom10'?1:0});
    if(kind==='aboveAverage')Object.assign(attributes,{aboveAverage:rule.type==='BelowAverage'?0:1,
      equalAverage:rule.equalAverage?1:null,stdDev:rule.stdDev||null});
    if(kind==='timePeriod')attributes.timePeriod=rule.period;
    const entry=xmlChild(sheetTag(xml,'conditionalFormatting',{sqref}),'cfRule',attributes);
    for(const expression of ruleExpressions(rule,ref(range[0],range[1])))xmlChild(entry,'formula',{},expression);
    if(kind==='colorScale'){
      const node=xmlChild(entry,kind);
      for(const t of rule.thresholds)writeCutoff(node,t,false);
      for(const t of rule.thresholds)xmlChild(node,'color',{rgb:excelRGB(t.color)});
    }
    if(kind==='dataBar')writeBar(entry,extendedRule(true),rule,id);
    if(kind==='iconSet')writeIconSet(entry,rule,false);
  }
}
