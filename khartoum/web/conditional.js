"use strict";
// An Excel rule may target disjoint areas. Its comparisons have a single
// relative origin and all the areas contribute to the same scale or rank.
function conditionalAreas(entry){return [entry.range,...(entry.also||[])]}
function conditionalContains(entry,x,y){
  return inRect(x,y,entry.range)||entry.also?.some(p=>inRect(x,y,p));
}
function conditionLimits(rule){
  if(rule.type==='DataBar')return [rule.min||'AutoMin',rule.max||'AutoMax'];
  return (rule.thresholds||[]).map(t=>t.cfvo);
}
const timePeriods={yesterday:'Yesterday',today:'Today',tomorrow:'Tomorrow',last7Days:'Last 7 days',
  lastWeek:'Last week',thisWeek:'This week',nextWeek:'Next week',lastMonth:'Last month',thisMonth:'This month',nextMonth:'Next month'};
function periodFormula(addr,period){
  const day='INT('+addr+')';
  if(period==='last7Days')return 'AND('+day+'>=TODAY()-6,'+day+'<=TODAY())';
  if(period.endsWith('Week')){
    const week='TODAY()-WEEKDAY(TODAY())+1',offset={lastWeek:-7,thisWeek:0,nextWeek:7}[period];
    return 'AND('+day+'>='+week+'+('+offset+'),'+day+'<'+week+'+('+(offset+7)+'))';
  }
  if(period.endsWith('Month')){
    const offset={lastMonth:-1,thisMonth:0,nextMonth:1}[period];
    return 'AND('+day+'>EOMONTH(TODAY(),'+(offset-1)+'),'+day+'<=EOMONTH(TODAY(),'+offset+'))';
  }
  return day+'=TODAY()'+({yesterday:'-1',today:'',tomorrow:'+1'}[period]||'');
}
function conditionFormula(entry,x,y){
  const {rule,range:[l,t]}=entry,addr=ref(x,y);
  const translate=v=>'('+translated('='+v,x-l,y-t).slice(1)+')';
  if(rule.type==='TimePeriod')return periodFormula(addr,rule.period);
  const left=translate(rule.formula||'');
  if(rule.type!=='CellIs')return left;
  const op={GreaterThan:'>',LessThan:'<',Equal:'=',NotEqual:'<>',LessThanOrEqual:'<=',GreaterThanOrEqual:'>='}[rule.operator];
  if(op)return addr+op+left;
  const right=translate(rule.formula2);
  const expression='AND('+addr+'>='+left+','+addr+'<='+right+')';
  return rule.operator==='NotBetween'?'NOT('+expression+')':expression;
}
// Above a few screens, the cell count alone no longer predicts work.
// One COUNTIFS per target can rescan a large range. Keep the same rule
// and evaluate it where needed, including print, sort and filter ranges.
const eagerRuleCells=2048;
function conditionQueries(sheets,lines){
  const checks=[],states=new Map(),pending=[];
  sheets.forEach((s,i)=>{
    for(const entry of s.rules||[]){
      const {rule,range:[l,t]}=entry;
      // A formula threshold describes the whole group. Evaluate it once
      // against this calculation, including edits on other worksheets.
      for(const threshold of conditionLimits(rule))if(threshold?.Formula){
        checks.push({threshold});
        lines.push('Q'+(i*tabStride+cellKey(t+1,l+1))+'\t'+packField(threshold.Formula.replace(/^=/,'')));
      }
      if(!['CellIs','Formula','TimePeriod'].includes(rule.type))continue;
      const enabled=new Set();
      states.set(entry,enabled);
      const areas=conditionalAreas(entry);
      const count=areas.reduce((n,[x,y,r,d])=>n+(r-x+1)*(d-y+1),0);
      if(count+checks.length>eagerRuleCells){
        pending.push({i,entry,enabled,seen:new Set()});
        continue;
      }
      for(const [x,y,r,d] of areas)for(let row=y;row<=d;row++)for(let col=x;col<=r;col++){
        const key=cellKey(row+1,col+1);
        checks.push({enabled,key});
        lines.push('Q'+(i*tabStride+key)+'\t'+packField(conditionFormula(entry,col,row)));
      }
    }
  });
  return {checks,states,pending};
}
// A full column can contain a million blank cells. Evaluate the actual
// viewport, printed page or sort/filter input, including blanks and spill
// children, in batches. Relative references use each target as their origin.
function prepareRuleWindow(m,tab,xs,ys){
  if(!m.pendingRules?.length||!xs.length||!ys.length)return;
  const queries=[],targets=[];
  function flush(){
    if(!queries.length)return;
    const values=m.probe(queries,true);
    for(const [j,{key,enabled,seen}] of targets.entries()){
      const v=values[j][0];
      if(v&&(v.type===4&&v.text==='TRUE'||v.type===1&&+v.text!==0))enabled.add(key);
      seen.add(key);
    }
    queries.length=targets.length=0;
  }
  for(const {i,entry,enabled,seen} of m.pendingRules){
    if(i!==tab)continue;
    if(seen.size>=blockLimit){seen.clear();enabled.clear()}
    const [l,t,r,d]=entry.range;
    const columns=entry.also?.length?xs:xs.filter(x=>x>=l&&x<=r);
    if(!columns.length)continue;
    for(const y of ys){
      if(!entry.also?.length&&(y<t||y>d))continue;
      for(const x of columns){
        const key=cellKey(y+1,x+1);
        if(seen.has(key)||!conditionalContains(entry,x,y))continue;
        queries.push({i,x,y,formula:conditionFormula(entry,x,y)});
        targets.push({key,enabled,seen});
        if(queries.length>=8192)flush();
      }
    }
  }
  flush();
}
function ruleStats(entry){
  if(model.ruleStats.has(entry))return model.ruleStats.get(entry);
  const counts=new Map(),numbers=[];
  let average=0,variance=0;
  for(const [key,cell] of model.results[book.index].cells){
    if(!conditionalContains(entry,key%maxCols,Math.floor(key/maxCols)))continue;
    const tag=cell.type+':'+cell.text.toUpperCase();
    counts.set(tag,(counts.get(tag)||0)+1);
    if(cell.type===1){
      const n=+cell.text,delta=n-average;
      numbers.push(n);
      average+=delta/numbers.length;
      variance+=delta*(n-average);
    }
  }
  numbers.sort((a,b)=>a-b);
  const result={counts,numbers,low:numbers[0]??0,high:numbers.at(-1)??0,average,sd:Math.sqrt(variance/numbers.length)};
  model.ruleStats.set(entry,result);
  return result;
}
function thresholdValue(threshold,stats){
  if(threshold==='Min')return stats.low;
  if(threshold==='Max')return stats.high;
  if(threshold==='AutoMin')return Math.min(stats.low,0);
  if(threshold==='AutoMax')return Math.max(stats.high,0);
  if(threshold?.Formula){
    const value=model.conditions.get(threshold)??NaN;
    if(!threshold.unit||threshold.unit==='Num')return value;
    threshold={[threshold.unit]:value};
  }
  if(threshold?.Num!=null)return +threshold.Num;
  if(threshold?.Percentile!=null){
    const x=(stats.numbers.length-1)*Math.max(0,Math.min(100,threshold.Percentile))/100;
    return stats.numbers[Math.floor(x)]*(1-x%1)+stats.numbers[Math.ceil(x)]*(x%1);
  }
  return stats.low+(stats.high-stats.low)*(threshold?.Percent||0)/100;
}
function ruleApplies(entry,cell,key){
  const {rule}=entry,k=rule.type;
  if(k==='CellIs'||k==='Formula'||k==='TimePeriod')return model.conditions.get(entry)?.has(key);
  if(k==='Errors'||k==='NotErrors')return (cell?.type===16)===(k==='Errors');
  if(k==='Blanks'||k==='NotBlanks')return (k==='Blanks')===!(cell?.text||'').trim();
  if(!cell)return false;
  const text=cell.text.toUpperCase();
  if(k==='Text'){
    const pattern=rule.value.toUpperCase();
    return rule.operator==='Contains'?text.includes(pattern):rule.operator==='NotContains'?!text.includes(pattern):
      rule.operator==='BeginsWith'?text.startsWith(pattern):text.endsWith(pattern);
  }
  const stats=ruleStats(entry);
  if(k==='UniqueValues'||k==='DuplicateValues')return (k==='UniqueValues')===(stats.counts.get(cell.type+':'+text)===1);
  if(cell.type!==1)return false;
  const num=+cell.text;
  if(k==='AboveAverage'||k==='BelowAverage'){
    const above=k==='AboveAverage',distance=(rule.stdDev||0)*stats.sd;
    const threshold=stats.average+(above?distance:-distance);
    return (rule.equalAverage&&num===threshold)||(above?num>threshold:num<threshold);
  }
  if(k==='Top10'||k==='Bottom10'){
    const values=stats.numbers;
    const n=Math.min(values.length,rule.percent?Math.ceil(values.length*rule.rank/100):rule.rank);
    return k==='Top10'?num>=values[values.length-n]:num<=values[n-1];
  }
  if(!['DataBar','ColorScale','IconSet'].includes(k))return false;
  return conditionLimits(rule).every(v=>Number.isFinite(thresholdValue(v,stats)));
}
function conditionalStyle(x,y,st,rules=current().rules){
  const cell=model.getCell(book.index,y+1,x+1),key=cellKey(y+1,x+1);
  const result={...st},matched=[];
  for(const entry of rules.slice().reverse()){
    if(!conditionalContains(entry,x,y)||!ruleApplies(entry,cell,key))continue;
    matched.push(entry);
    if(entry.rule.stop_if_true)break;
  }
  for(const entry of matched.reverse()){
    const {rule}=entry,fmt=rule.format;
    if(fmt){
      if(fmt.fill?.color)result.bg=fmt.fill.color;
      if(fmt.numFmt)result.numFmt=fmt.numFmt;
      const f=fmt.font||{};
      if(f.color){result.color=f.color;result.conditionalInk=true}
      if(f.b)result.bold=true;if(f.i)result.italic=true;if(f.u)result.underline=true;if(f.strike)result.strike=true;
    }
    if(!cell||cell.type!==1)continue;
    const n=+cell.text;
    if(rule.type==='DataBar'){
      const bar=conditionalBar(rule,ruleStats(entry),n);
      Object.assign(result,bar);
      if(rule.show_value===false)result.hideValue=true;
    }
    if(rule.type==='IconSet'&&rule.thresholds?.length){
      result.symbol=symbolFor(rule,ruleStats(entry),n);
      if(rule.show_value===false)result.hideValue=true;
    }
    if(rule.type==='ColorScale'&&rule.thresholds?.length>=2){
      const stats=ruleStats(entry),colors=rule.thresholds;
      let i=1;
      while(i<colors.length-1&&thresholdValue(colors[i].cfvo,stats)<n)i++;
      const a=colors[i-1],b=colors[i],lo=thresholdValue(a.cfvo,stats),hi=thresholdValue(b.cfvo,stats);
      const fraction=Math.max(0,Math.min(100,(n-lo)/(hi-lo||1)*100));
      result.bg='color-mix(in srgb,'+b.color+' '+fraction+'%,'+a.color+')';
    }
  }
  return result;
}
