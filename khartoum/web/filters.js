"use strict";
const filterPairs={eq:'equal',ne:'notEqual',gt:'greaterThan',lt:'lessThan',gte:'greaterThanOrEqual',lte:'lessThanOrEqual'};
const filterOperators=[['eq','Equals'],['ne','Does not equal'],['gt','Greater than'],['gte','At least'],['lt','Less than'],['lte','At most'],
  ['begins','Starts with'],['ends','Ends with'],['contains','Text contains'],['not','Text does not contain'],['matches','Matches wildcard'],['rejects','Excludes wildcard']];
const filterRanks=['top','bottom','topPercent','bottomPercent'];
const filterVisuals=['cellColor','fontColor','icon'];
const dateGroupParts=['year','month','day','hour','minute','second'];
// Match Excel's *, ? and ~ without compiling user input as a regular expression.
function wildcardTest(pattern){
  const tokens=[],any=Symbol(),star=Symbol(),chars=Array.from(pattern.toLowerCase());
  for(let i=0;i<chars.length;i++){
    const c=chars[i];
    if(c==='~'&&['*','?','~'].includes(chars[i+1]))tokens.push(chars[++i]);
    else if(c==='?')tokens.push(any);
    else if(c!=='*')tokens.push(c);
    else if(tokens.at(-1)!==star)tokens.push(star);
  }
  return value=>{
    const s=Array.from(value.toLowerCase());
    let i=0,j=0,last=-1,back=0;
    while(i<s.length){
      if(tokens[j]===star){last=j++;back=i}
      else if(tokens[j]===any||tokens[j]===s[i]){i++;j++}
      else if(last>=0){j=last+1;i=++back}
      else return false;
    }
    while(tokens[j]===star)j++;
    return j===tokens.length;
  };
}
function filterDateParts(n){
  const d=n==null?null:worksheetCalendar(n);
  return d&&[d.y,d.m,d.d,d.H,d.M,d.S];
}
function filterTest({op,text=''}){
  const target=String(text).toLowerCase(),numericTarget=numeric(target);
  const wildcard=['matches','rejects'].includes(op)?wildcardTest(target):null;
  return (v,n)=>{
    if(op==='empty')return v==='';
    if(op==='filled')return v!=='';
    if(wildcard)return wildcard(v)===(op==='matches');
    const str=v.toLowerCase();
    if(op==='eq'||op==='ne')return (numericTarget&&n!==null?n===+target:str===target)===(op==='eq');
    if(op==='not')return !str.includes(target);
    if(op==='begins')return str.startsWith(target);
    if(op==='ends')return str.endsWith(target);
    if(['gt','lt','gte','lte'].includes(op)){
      if(!v||numericTarget&&n===null)return false;
      const c=numericTarget?n-Number(target):str.localeCompare(target);
      return op==='gt'?c>0:op==='gte'?c>=0:op==='lte'?c<=0:c<0;
    }
    return str.includes(target);
  };
}
function filterPredicate(m,s,i,rows,rule){
  const {x,op}=rule,read=y=>m.getCell(i,y+1,x+1);
  let test;
  if(rule.include||rule.dates){
    const set=new Set((rule.include||[]).map(v=>v.toLowerCase()));
    const groups=(rule.dates||[]).map(values=>values.join('/')),times=new Set(groups);
    test=(v,n)=>{
      if(set.has(v.toLowerCase())||n!==null&&set.has(String(n)))return true;
      if(!times.size)return false;
      const parts=filterDateParts(n);
      return !!parts&&parts.some((_,i)=>times.has(parts.slice(0,i+1).join('/')));
    };
  }else if(filterRanks.includes(op)||['aboveAverage','belowAverage'].includes(op)){
    const nums=[];
    for(const y of rows){
      const cell=read(y);
      if(cell?.type===1)nums.push(+cell.text);
    }
    if(filterRanks.includes(op)){
      const top=op.startsWith('top');
      nums.sort((a,b)=>a-b);
      const rank=Math.min(nums.length,Math.max(1,Math.ceil(op.endsWith('Percent')?nums.length*+rule.text/100:+rule.text)));
      const threshold=nums[top?nums.length-rank:rank-1];
      test=(_,n)=>n!==null&&(top?n>=threshold:n<=threshold);
    }else{
      const mean=nums.reduce((a,n)=>a+n,0)/nums.length;
      test=(_,n)=>n!==null&&(op==='aboveAverage'?n>mean:n<mean);
    }
  }else if(op==='dynamic'){
    const [start,end]=filterDateLimits(rule.period,m.lastCalculation);
    test=(_,n)=>n!==null&&n>=start&&n<end;
  }else if(filterVisuals.includes(op)){
    prepareRuleWindow(m,i,[x],rows);
    return y=>{
      const original=model,tab=book.index;
      try{
        model=m;book.index=i;
        const style=visualStyle(x,y,styleAt(x,y));
        if(op==='icon')return style.symbol?.family===rule.icon.family&&style.symbol.index===rule.icon.index;
        return String(style[op==='cellColor'?'bg':'color']||'').toUpperCase()===rule.color.toUpperCase();
      }finally{model=original;book.index=tab}
    };
  }else{
    const first=filterTest(rule),second=rule.other&&filterTest(rule.other);
    test=second?(v,n)=>rule.or?first(v,n)||second(v,n):first(v,n)&&second(v,n):first;
  }
  return y=>{
    const cell=read(y);
    return test(cell?.formatted??'',cell?.type===1?+cell.text:null);
  };
}
const dynamicDateLabels={...timePeriods,thisQuarter:'This quarter',lastQuarter:'Last quarter',nextQuarter:'Next quarter',
  thisYear:'This year',lastYear:'Last year',nextYear:'Next year',yearToDate:'Year to date'};
function filterDateLimits(period,now){
  const offsetDays=excelOffset(),day=Math.floor(now)-offsetDays,date=filterDateParts(day);
  const [year,month]=date,offset=/^last/.test(period)?-1:/^next/.test(period)?1:0;
  const first=(y,m)=>Date.UTC(y,m,1)/86400000+25569-offsetDays;
  if(period==='last7Days')return [day-6,day+1];
  if(period.endsWith('Week')){
    const start=day-(day+offsetDays-1)%7+offset*7;return [start,start+7];
  }
  if(period==='yearToDate')return [first(year,0),day+1];
  if(/(?:Month|Quarter|Year)$/.test(period)){
    const width=period.endsWith('Month')?1:period.endsWith('Quarter')?3:12;
    const start=(Math.floor((month-1)/width)+offset)*width;
    return [first(year,start),first(year,start+width)];
  }
  const value=day+({tomorrow:1,today:0,yesterday:-1}[period]||0);
  return [value,value+1];
}
function filteredWorkbookRows(m){
  return book.sheets.map((s,i)=>{
    const skip=s.advanced?.hidden||[],excluded=new Set();
    if(s.savedFilterRows&&columnFilters(s).length)return new Set([...skip,...s.savedFilterRows]);
    function apply(rows,rules){
      const accept=rules.map(rule=>filterPredicate(m,s,i,rows,rule));
      for(const y of rows)if(!accept.every(test=>test(y)))excluded.add(y);
    }
    const rules=sheetFilters(s);
    if(rules.length){
      const top=s.autoFilter?.[1]??0,bottom=s.autoFilter?.[3]??maxRows-1;
      const rows=[];
      if(s.autoFilter&&bottom-top<=blockLimit){
        for(let y=top+1;y<=bottom;y++)rows.push(y);
      }else for(const row of m.results[i].rows.keys())if(row-1>top&&row-1<=bottom)rows.push(row-1);
      apply(rows,rules);
    }
    for(const table of s.tables||[])if(table.filters?.length){
      const [,t,,d]=tableBody(table);
      apply(seq(d-t+1).map(j=>j+t),table.filters);
    }
    // Excel saves the last applied visibility. Edits, imports and cached
    // formulas can leave that different from a fresh evaluation. Keep the
    // stored result in that case until the user chooses Reapply filters.
    if(importedVisibility.has(s)){
      const hidden=new Set(s.hiddenRows||[]);
      if(Array.from(excluded).some(y=>!hidden.has(y))){
        s.savedFilterRows=Array.from(excluded).filter(y=>hidden.has(y));
        return new Set([...skip,...s.savedFilterRows]);
      }
    }
    for(const y of skip)excluded.add(y);
    return excluded;
  });
}
function reapplyFilters(){
  requireAction(current(),'autoFilter');
  change(()=>{refreshAdvanced(current());delete current().savedFilterRows});
  revealCell(a.x,a.y);
}
