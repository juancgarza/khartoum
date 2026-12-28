"use strict";
function timeFraction(text){
  if(numeric(text))return +text;
  const match=/^(\d{1,2}):(\d{2})(?::(\d\d)(?:\.(\d+))?)?\s*(AM|PM)?$/i.exec(text.trim());
  if(!match)return NaN;
  let h=+match[1];
  const min=+match[2],sec=+(match[3]||0)+Number('0.'+(match[4]||'0'));
  if(min>59||sec>=60||h>23)return NaN;
  if(match[5]){
    if(h<1||h>12)return NaN;
    h=h%12+(match[5].toUpperCase()==='PM'?12:0);
  }
  return ((h*60+min)*60+sec)/86400;
}
function validationTime(n){
  return new Date(Math.round(n*86400*1000)).toISOString().slice(11,19).replace(/:00$/,'');
}
function validationFormula(rule,text,x,y){
  const [l,t]=rule.range;
  return translated('='+text.replace(/^=/,''),x-l,y-t).slice(1);
}
function listFormula(rule,x,y){
  return rule.relative?validationFormula(rule,rule.source,x,y):rule.source.replace(/^=/,'');
}
function staticChoices(source,i,calc){
  const {i:tab,range}=sourceArea(source,i),[l,t,r,d]=range;
  safeArea(...range,10000);
  const out=new Set();
  for(let y=t;y<=d;y++)for(let x=l;x<=r;x++){
    const v=calc.getFormattedCellValue(tab,y+1,x+1);
    if(v)out.add(v);
  }
  return [...out];
}
function probeChoices(cells){
  const out=new Set();
  for(const cell of cells)if(cell.type!==16&&cell.text!=='')out.add(cell.text);
  return [...out];
}
function choicesFor(rule,x=rule?.range?.[0],y=rule?.range?.[1],i=book.index,calc=model){
  if(!rule)return null;
  if(rule.kind==='list')return rule.options;
  if(rule.kind!=='range')return null;
  const source=listFormula(rule,x,y);
  try{return staticChoices(source,i,calc)}
  catch{
    const [cells]=calc.probe([{x,y,i,formula:'TOCOL('+source+',3)'}]);
    return probeChoices(cells);
  }
}
function allowedOption(options,v,cell){
  const value=v.replace(/^'/,'').toUpperCase();
  return options.some(option=>option.toUpperCase()===value||
    cell&&cell.type!==16&&(cell.text.toUpperCase()===option.toUpperCase()||cell.formatted.toUpperCase()===option.toUpperCase()||
      cell.type===1&&numeric(option)&&+option===+cell.text));
}
function validationConflict(rule,x,y){
  const message=rule.message||'Invalid value in '+ref(x,y)+'. Check Data → Data validation.';
  return rule.errorTitle?rule.errorTitle+' · '+message:message;
}
function validationHint(x,y){
  const rule=validationAt(x,y);
  return rule?.showPrompt?[rule.promptTitle,rule.prompt].filter(Boolean).join(' · '):'';
}

// Validate one final state per transaction. In particular, a custom formula
// can refer to a different cell changed by the same paste or macro. Do not
// validate intermediate states or leave behind the first half of a paste.
let validationWrites=null;
function validationResults(checks,calc=model){
  const probes=[],deferred=[],issues=[],cached=new Map();
  function test(pos,formula,read){
    const {x,y,i}=pos;
    probes.push({x,y,i,formula});
    deferred.push(read);
  }
  for(const pos of checks){
    const {i,x,y,rule,v}=pos,kind=rule.kind,addr=ref(x,y);
    const cell=calc.getCell(i,y+1,x+1);
    const fail=()=>issues.push({rule,x,y,addr,message:
      (groupedSheets().length&&book.sheets[i]?book.sheets[i].name+' · ':'')+validationConflict(rule,x,y)});
    if(kind==='any')continue;
    if(v===''){if(rule.allowBlank===false)fail();continue}
    if(kind==='custom'){
      test(pos,validationFormula(rule,rule.predicate,x,y),([c])=>{
        if(!(c?.type===4&&c.text==='TRUE'||c?.type===1&&Number(c.text)!==0))fail();
      });
      continue;
    }
    if(kind==='checkbox'){
      if(!/^(true|false)$/i.test(v)&&cell?.type!==4)fail();
      continue;
    }
    if(kind==='list'||kind==='range'){
      let options=rule.options;
      if(kind==='range'){
        const source=listFormula(rule,x,y),key=i+'!'+source;
        if(!cached.has(key)){
          try{cached.set(key,staticChoices(source,i,calc))}catch{cached.set(key,null)}
        }
        options=cached.get(key);
        if(!options){
          test(pos,'TOCOL('+source+',3)',cells=>{if(!allowedOption(probeChoices(cells),v,cell))fail()});
          continue;
        }
      }
      if(!allowedOption(options,v,cell))fail();
      continue;
    }
    const n=kind==='length'?Array.from(cell?.text||'').length:cell?.type===1?+cell.text:NaN;
    if(!Number.isFinite(n)||kind==='whole'&&!Number.isInteger(n)||kind==='time'&&(n<0||n>=1)){fail();continue}
    if(rule.firstFormula||rule.secondFormula){
      const expression=label=>rule[label+'Formula']?'('+validationFormula(rule,rule[label+'Formula'],x,y)+')':String(rule[label]);
      const left=expression('first'),right=expression('second'),num=String(n);
      const op={equal:'=',notEqual:'<>',greaterThan:'>',greaterThanOrEqual:'>=',lessThan:'<',lessThanOrEqual:'<='}[rule.op];
      const compare=op?num+op+left:'AND('+num+'>='+left+','+num+'<='+right+')';
      test(pos,rule.op==='notBetween'?'NOT('+compare+')':compare,([result])=>{
        if(result?.type!==4||result.text!=='TRUE')fail();
      });
    }else if(!validComparison(rule.op,n,+rule.first,+rule.second))fail();
  }
  if(probes.length){
    const results=calc.probe(probes);
    for(const [j,read] of deferred.entries())read(results[j]);
  }
  return issues;
}
function validateWrites(writes,calc=model,interactive=true){
  if(!writes?.size)return;
  const issues=validationResults(writes.values(),calc);
  const stop=issues.find(({rule})=>!['warning','information','off'].includes(rule.alert));
  if(stop)throw Error(stop.message);
  const advisory=issues.find(({rule})=>rule.alert!=='off');
  if(advisory&&interactive&&!window.confirm(advisory.message+'\n\nKeep the entry anyway?'))throw Error('Entry cancelled.');
}
function clearOrValidate(x,y,v){
  const rule=validationAt(x,y),addr=ref(x,y);
  if(rule){
    if(rule.alert==='off'||rule.kind==='any')return;
    const i=book.index,pos={i,x,y,rule,v},key=i*tabStride+cellKey(y+1,x+1);
    if(validationWrites){validationWrites.set(key,pos);return}
    const trial=trialModel();
    trial.setUserInput(i,y+1,x+1,inputText(v));
    trial.evaluate();
    validateWrites(new Map([[key,pos]]),trial,false);
    return;
  }
  const options=styleAt(x,y).choices;
  if(options?.length&&v!==''&&!options.includes(String(v)))throw Error('Choose a value from the dropdown for '+addr);
}
function validationSnapshot(checks,calc){
  const prior=validationWrites;
  validationWrites=new Map();
  try{
    for(const {x,y,v} of checks)clearOrValidate(x,y,v);
    validateWrites(validationWrites,calc,false);
  }finally{validationWrites=prior}
}
let validationMarkers=new WeakMap();
function circleInvalidData(){
  const s=current();
  if(validationMarkers.has(s)){validationMarkers.delete(s);render();return}
  const checks=new Map();
  for(const rule of s.validations||[]){
    const [l,t,r,d]=rule.range;
    const add=(x,y)=>{
      const v=raw(x,y);
      if(v===''&&rule.allowBlank!==false)return;
      checks.set(ref(x,y),{x,y,i:book.index,rule,v});
    };
    if((r-l+1)*(d-t+1)<=blockLimit){
      for(let y=t;y<=d;y++)for(let x=l;x<=r;x++)add(x,y);
    }else for(const [x,y] of entries(s))if(inRect(x,y,rule.range))add(x,y);
  }
  const invalid=validationResults(checks.values());
  if(invalid.length){
    validationMarkers.set(s,new Set(invalid.slice(0,255).map(p=>p.addr)));
    const {x,y}=invalid[0];
    render();select(x,y);
  }
  notice(invalid.length?invalid.length+' invalid '+(invalid.length===1?'entry':'entries')+
    (invalid.length>255?' · First 255 circled':''):'No invalid entries found.');
}
