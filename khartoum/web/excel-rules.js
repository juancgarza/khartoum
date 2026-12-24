"use strict";
function excelRuleColor(el,theme){
  if(!el)return;
  if(attr(el,'rgb'))return colorValue(theme,'#'+attr(el,'rgb').slice(-6));
  if(el.hasAttribute('theme'))return colorValue(theme,[+attr(el,'theme'),+attr(el,'tint')]);
}
function readDifferentialStyles(files,theme){
  const styles=xmlPart(files,'xl/styles.xml',false);
  return childrenNamed(firstTag(styles,'dxfs'),'dxf').map(dxf=>{
    const font=child(dxf,'font'),fill=child(dxf,'fill');
    const has=name=>!!child(font,name)&&!['0','false','none'].includes(attr(child(font,name),'val'));
    return {font:{color:excelRuleColor(child(font,'color'),theme),b:has('b'),u:has('u'),i:has('i'),strike:has('strike')},
      fill:{color:excelRuleColor(firstTag(fill,'fgColor')||firstTag(fill,'bgColor'),theme)}};
  });
}
const ruleKinds={CellIs:'cellIs',Formula:'expression',Blanks:'containsBlanks',NotBlanks:'notContainsBlanks',Errors:'containsErrors',
  DuplicateValues:'duplicateValues',UniqueValues:'uniqueValues',AboveAverage:'aboveAverage',BelowAverage:'aboveAverage',
  Top10:'top10',Bottom10:'top10',ColorScale:'colorScale',DataBar:'dataBar',IconSet:'iconSet'};
const textKinds={Contains:'containsText',BeginsWith:'beginsWith',EndsWith:'endsWith'};
const initialCap=s=>s[0]?.toUpperCase()+s.slice(1);
const initialLower=s=>s[0]?.toLowerCase()+s.slice(1);
function importRules(xml,s,formats,theme,warnings){
  const rules=[];
  for(const item of descendants(xml,'conditionalFormatting')){
    for(const cf of childrenNamed(item,'cfRule')){
      const kind=attr(cf,'type'),text=Object.keys(textKinds).find(k=>textKinds[k]===kind);
      let type=text?'Text':Object.keys(ruleKinds).find(k=>ruleKinds[k]===kind);
      if(!type){warnings.add('some conditional formatting rules');continue}
      if(kind==='aboveAverage'&&cf.hasAttribute('aboveAverage')&&!flag(cf,'aboveAverage'))type='BelowAverage';
      if(kind==='top10'&&flag(cf,'bottom'))type='Bottom10';
      const rule={type,stop_if_true:flag(cf,'stopIfTrue')};
      if(cf.hasAttribute('dxfId'))rule.format=formats[+attr(cf,'dxfId')];
      if(text){rule.operator=text;rule.value=attr(cf,'text')}
      if(type==='CellIs'||type==='Formula'){
        const fs=childrenNamed(cf,'formula').map(f=>decodeFormula(f.textContent).slice(1));
        rule.formula=fs[0]||'';
        if(type==='CellIs'){rule.operator=initialCap(attr(cf,'operator')||'equal');rule.formula2=fs[1]??null}
      }
      if(kind==='top10'){rule.rank=+attr(cf,'rank')||10;rule.percent=flag(cf,'percent')}
      if(type==='ColorScale'||type==='DataBar'||type==='IconSet'){
        const src=child(cf,kind),colors=childrenNamed(src,'color');
        rule.show_value=!src?.hasAttribute('showValue')||flag(src,'showValue');
        const thresholds=childrenNamed(src,'cfvo').map((el,j)=>{
          const key=initialCap(attr(el,'type')||'num'),value=attr(el,'val');
          const cfvo=value?{[key]:key==='Formula'?value:+value}:key;
          const color=excelRuleColor(colors[j],theme)||['#cf4336','#e7a43c','#118d67'][j]||'#118d67';
          return {cfvo,color,icon:'Circle',is_strict:el.hasAttribute('gte')&&!flag(el,'gte')};
        });
        if(type==='DataBar')Object.assign(rule,{positive_color:thresholds[0]?.color||'#138967',negative_color:'#db635e',min:thresholds[0]?.cfvo,max:thresholds[1]?.cfvo});
        else rule.thresholds=thresholds;
      }
      for(const area of attr(item,'sqref').split(/\s+/)){
        try{rules.push({range:rangeOf(area),rule,priority:+attr(cf,'priority')})}
        catch{warnings.add('some conditional format ranges')}
      }
    }
  }
  if(rules.length)s.rules=rules.sort((a,b)=>b.priority-a.priority).map(({range,rule})=>({range,rule}));
}
function writeExcelRules({s,xml,styles}){
  let priority=s.rules?.length||0;
  for(const {range,rule} of s.rules||[]){
    const kind=rule.type==='Text'?textKinds[rule.operator]:ruleKinds[rule.type];
    if(!kind)continue;
    const attributes={type:kind,priority:priority--,dxfId:styles.differential(rule.format),stopIfTrue:rule.stop_if_true?1:null};
    if(kind==='cellIs')attributes.operator=initialLower(rule.operator);
    if(rule.type==='Text'){attributes.operator=kind;attributes.text=rule.value}
    if(kind==='top10')Object.assign(attributes,{rank:rule.rank,percent:rule.percent?1:0,bottom:rule.type==='Bottom10'?1:0});
    if(kind==='aboveAverage')attributes.aboveAverage=rule.type==='BelowAverage'?0:1;
    const entry=xmlChild(sheetTag(xml,'conditionalFormatting',{sqref:selectionAddress(range)}),'cfRule',attributes);
    if(rule.formula!=null)xmlChild(entry,'formula',{},encodeFormula(rule.formula));
    if(rule.formula2!=null)xmlChild(entry,'formula',{},encodeFormula(rule.formula2));
    const addr=ref(range[0],range[1]);
    if(rule.type==='Text'){
      const text='"'+rule.value.replaceAll('"','""')+'"';
      const formula=rule.operator==='Contains'?'NOT(ISERROR(SEARCH('+text+','+addr+')))':
        (rule.operator==='BeginsWith'?'LEFT':'RIGHT')+'('+addr+',LEN('+text+'))='+text;
      xmlChild(entry,'formula',{},formula);
    }
    if(rule.type==='Errors')xmlChild(entry,'formula',{},'ISERROR('+addr+')');
    if(rule.type==='Blanks'||rule.type==='NotBlanks')xmlChild(entry,'formula',{},'LEN(TRIM('+addr+'))'+(rule.type==='Blanks'?'=':'>')+'0');
    if(['colorScale','iconSet','dataBar'].includes(kind)){
      const node=xmlChild(entry,kind,{iconSet:kind==='iconSet'?'3TrafficLights1':null,showValue:rule.show_value===false?0:null});
      const thresholds=kind==='dataBar'?[{cfvo:rule.min||'Min'},{cfvo:rule.max||'Max'}]:rule.thresholds;
      for(const {cfvo,is_strict} of thresholds){
        const [tag,val]=typeof cfvo==='string'?[cfvo]:Object.entries(cfvo)[0];
        xmlChild(node,'cfvo',{type:initialLower(tag),val,gte:is_strict?0:null});
      }
      if(kind==='colorScale')for(const t of thresholds)xmlChild(node,'color',{rgb:excelRGB(t.color)});
      if(kind==='dataBar')xmlChild(node,'color',{rgb:excelRGB(rule.positive_color)});
    }
  }
}
