"use strict";
// Custom conditions run in the same Blood calculation as the sheet. Translate
// relative addresses from the top-left of the applied range for each target.
function conditionQueries(sheets,lines,inputs){
  const checks=[],states=new Map();
  sheets.forEach((s,i)=>{
    for(const entry of s.rules||[]){
      const {range,rule}=entry;
      if(!['CellIs','Formula'].includes(rule.type))continue;
      const [l,t,r,d]=range,enabled=new Set();
      states.set(entry,enabled);
      const add=(x,y)=>{
        if(checks.length>=blockLimit)throw Error('Limit of 250,000 conditional formula checks per workbook.');
        const key=cellKey(y+1,x+1),addr=ref(x,y);
        const translate=v=>translated('='+v,x-l,y-t).slice(1);
        const left='('+translate(rule.formula)+')';
        let expression=left;
        if(rule.type==='CellIs'){
          const op={GreaterThan:'>',LessThan:'<',Equal:'=',NotEqual:'<>',LessThanOrEqual:'<=',GreaterThanOrEqual:'>='}[rule.operator];
          if(op)expression=addr+op+left;
          else{
            const right='('+translate(rule.formula2)+')';
            expression='AND('+addr+'>='+left+','+addr+'<='+right+')';
            if(rule.operator==='NotBetween')expression='NOT('+expression+')';
          }
        }
        checks.push({enabled,key});
        lines.push('Q'+(i*tabStride+key)+'\t'+packField(expression));
      };
      if((r-l+1)*(d-t+1)>blockLimit){
        for(const key of inputs[i].keys()){
          const x=key%maxCols,y=Math.floor(key/maxCols);
          if(inRect(x,y,range))add(x,y);
        }
      }else for(let y=t;y<=d;y++)for(let x=l;x<=r;x++)add(x,y);
    }
  });
  return {checks,states};
}
function ruleStats(entry){
  if(model.ruleStats.has(entry))return model.ruleStats.get(entry);
  const counts=new Map(),numbers=[];
  let sum=0;
  for(const [key,cell] of model.results[book.index].cells){
    if(!inRect(key%maxCols,Math.floor(key/maxCols),entry.range))continue;
    const tag=cell.type+':'+cell.text.toUpperCase();
    counts.set(tag,(counts.get(tag)||0)+1);
    if(cell.type===1){numbers.push(+cell.text);sum+=+cell.text}
  }
  numbers.sort((a,b)=>a-b);
  const result={counts,numbers,low:numbers[0]??0,high:numbers.at(-1)??0,average:sum/numbers.length};
  model.ruleStats.set(entry,result);
  return result;
}
function thresholdValue(threshold,stats){
  if(threshold==='Min'||threshold==='AutoMin')return stats.low;
  if(threshold==='Max'||threshold==='AutoMax')return stats.high;
  if(threshold?.Num!=null)return +threshold.Num;
  if(threshold?.Percentile!=null){
    const x=(stats.numbers.length-1)*threshold.Percentile/100;
    return stats.numbers[Math.floor(x)]*(1-x%1)+stats.numbers[Math.ceil(x)]*(x%1);
  }
  return stats.low+(stats.high-stats.low)*(threshold?.Percent||0)/100;
}
function ruleApplies(entry,cell,key){
  const {rule}=entry,k=rule.type;
  if(k==='CellIs'||k==='Formula')return model.conditions.get(entry)?.has(key);
  if(k==='Errors')return cell?.type===16;
  if(k==='Blanks'||k==='NotBlanks')return (k==='Blanks')===!cell?.text;
  if(!cell)return false;
  const text=cell.text.toUpperCase();
  if(k==='Text'){
    const pattern=rule.value.toUpperCase();
    return rule.operator==='Contains'?text.includes(pattern):rule.operator==='BeginsWith'?text.startsWith(pattern):text.endsWith(pattern);
  }
  const stats=ruleStats(entry);
  if(k==='UniqueValues'||k==='DuplicateValues')return (k==='UniqueValues')===(stats.counts.get(cell.type+':'+text)===1);
  if(cell.type!==1)return false;
  const num=+cell.text;
  if(k==='AboveAverage'||k==='BelowAverage')return k==='AboveAverage'?num>stats.average:num<stats.average;
  if(k==='Top10'||k==='Bottom10'){
    const values=stats.numbers;
    const n=Math.min(values.length,rule.percent?Math.ceil(values.length*rule.rank/100):rule.rank);
    return k==='Top10'?num>=values[values.length-n]:num<=values[n-1];
  }
  return ['DataBar','ColorScale','IconSet'].includes(k);
}
function conditionalStyle(x,y,st){
  const cell=model.getCell(book.index,y+1,x+1),key=cellKey(y+1,x+1);
  const result={...st},matched=[];
  for(const entry of current().rules.slice().reverse()){
    if(!inRect(x,y,entry.range)||!ruleApplies(entry,cell,key))continue;
    matched.push(entry);
    if(entry.rule.stop_if_true)break;
  }
  for(const entry of matched.reverse()){
    const {rule}=entry,fmt=rule.format;
    if(fmt){
      if(fmt.fill?.color)result.bg=fmt.fill.color;
      const f=fmt.font||{};
      if(f.color)result.color=f.color;
      if(f.b)result.bold=true;if(f.i)result.italic=true;if(f.u)result.underline=true;if(f.strike)result.strike=true;
    }
    if(!cell||cell.type!==1)continue;
    const n=+cell.text;
    if(rule.type==='DataBar'){
      const stats=ruleStats(entry);
      const min=Math.min(0,thresholdValue(rule.min||'Min',stats)),max=Math.max(0,thresholdValue(rule.max||'Max',stats));
      const scale=v=>Math.max(0,Math.min(100,(v-min)/(max-min||1)*100));
      const start=scale(0),end=scale(n),shade=n>=0?rule.positive_color:rule.negative_color;
      const low=Math.min(start,end)+'%',high=Math.max(start,end)+'%';
      const tint='color-mix(in srgb,'+shade+' 48%,transparent)';
      result.bar='linear-gradient(to right,transparent '+low+', '+tint+' '+low+', '+tint+' '+high+', transparent '+high+')';
      if(rule.show_value===false)result.hideValue=true;
    }
    if(rule.type==='IconSet'&&rule.thresholds?.length){
      const stats=ruleStats(entry);
      const item=rule.thresholds.findLast(t=>t.is_strict?n>thresholdValue(t.cfvo,stats):n>=thresholdValue(t.cfvo,stats))||rule.thresholds[0];
      const glyph={ArrowUp:'↑',ArrowRight:'→',ArrowDown:'↓',ArrowAngleUp:'↗',ArrowAngleDown:'↘',TriangleUp:'▲',TriangleDown:'▼',Star:'★',Heart:'♥',Cross:'✕',Check:'✓',Exclamation:'!',Flag:'⚑'};
      result.glyph=glyph[item.icon]||'●';
      result.glyphColor=item.color;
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
