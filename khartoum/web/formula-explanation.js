'use strict';
// Only describe a fully resolved, visible calculation. Intermediate values
// could expose a hidden input even when the formula result itself is public.
function explanationAllowed(scope,point,state,authorizeSpills=null,authorizeName=null){
  if(state.clipped||state.formula.length>8192||state.formula!==model.getCellContent(point.i,point.y+1,point.x+1))return false;
  // The spill operator can include cells well outside the visible anchor.
  if(state.formula.includes('#')){
    if(authorizeSpills){
      if(!authorizeSpills(scope,point,state))return false;
    }else if(/(?:[\d)$]|\s)#(?![A-Za-z])/.test(maskedTables(state.formula).replace(/"(?:[^"]|"")*"/g,'')))return false;
  }
  if(state.reads.some(([first,last])=>!scope.visibleRange(first,last)))return false;
  if(state.steps.some(({target})=>target<book.sheets.length*tabStride&&!scope.visibleId(target)))return false;
  const {i,x,y}=point;
  for(const part of structuredTokens(state.formula)){
    const source=structuredTarget(part,i,x,y);
    if(!source||part.external||part.field)return false;
    const range=tableReferenceRange(source.table,part.spec,y);
    if(!range)return false;
    const [l,,r]=range,top=source.table.range[1];
    if(!scope.visibleRange(auditId(source.i,l,top),auditId(source.i,r,top)))return false;
  }
  // Indirect addresses, service calls, custom names and data source formulas
  // can involve data beyond the literal references. Keep the final result
  // available and withhold the transcript in those cases.
  const hidden=/^(?:INDIRECT|OFFSET|RTD|CELL|INFO|FORMULATEXT|GETPIVOTDATA|CUBE.*|WEBSERVICE|FILTERXML|STOCKHISTORY|IMPORTCSV|IMPORTTEXT|IMAGE|TRANSLATE|DETECTLANGUAGE|PHONETIC|FIELDVALUE|ENTITY|HYPERLINK)$/;
  for(const {token} of tokensOf(state.formula)){
    const ref=token.Range||token.Reference;
    if(ref){
      if(ref.sheet&&/[:\[\]]/.test(ref.sheet))return false;
      if(ref.sheet&&!scope.tabs().some(j=>book.sheets[j].name.toLowerCase()===ref.sheet.toLowerCase()))return false;
      continue;
    }
    const id=token.Ident?.toUpperCase();
    if(!id||hidden.test(id))return false;
    // A paired comparison can separately prove a direct name resolves
    // to the same authorized rectangle in both files. A transcript cannot.
    if(authorizeName?.(point,token))continue;
    if(token.sheet||lookupDefinition(id,i))return false;
    if(!token.local&&id!=='TRUE'&&id!=='FALSE'&&(!token.call||!bloodFunctions.has(id)))return false;
  }
  for(const {i:tab,range:[l,t,r,d]} of directReferences(state.formula,i,x,y)){
    if(!scope.visibleRange(auditId(tab,l,t),auditId(tab,r,d)))return false;
  }
  // Refuse expanded definitions rather than describing fragments that
  // were not part of the selected source.
  return state.events.every(e=>state.formula.includes(e.source??e.test));
}

function explainOperator(item){
  const chars=Array.from(item.source),op=item.operator;
  const left=agentText(chars.slice(0,item.length).join('').trim(),80);
  const right=agentText(chars.slice(item.length).join('').trimStart().slice(op.length).trim(),80);
  const comparison={'=':'equals','<>':'differs from','<':'is below','<=':'is at most','>':'is above','>=':'is at least'};
  if(Object.hasOwn(comparison,op))return 'Check whether '+left+' '+comparison[op]+' '+right+'.';
  switch(op){
    case '+':return 'Add '+left+' and '+right+'.';
    case '-':return 'Subtract '+right+' from '+left+'.';
    case '*':return 'Multiply '+left+' by '+right+'.';
    case '/':return 'Divide '+left+' by '+right+'.';
    case '^':return 'Raise '+left+' to the power of '+right+'.';
    case '&':return 'Join the text of '+left+' and '+right+'.';
    case '%':return 'Divide '+left+' by 100 to get a percentage.';
  }
  return 'Calculate this expression.';
}
function explainCall({name,args}){
  const [a,b,c,d]=args.map(v=>agentText(v,72));
  const brief=agentText(args.join(', '),135);
  switch(name){
    case 'SUM':return 'Add the numbers in '+brief+'.';
    case 'AVERAGE':return 'Find the arithmetic mean of '+brief+'.';
    case 'COUNT':return 'Count the numeric values in '+brief+'.';
    case 'COUNTA':return 'Count values in '+brief+', including empty text.';
    case 'COUNTBLANK':return 'Count blank cells and empty text in '+brief+'.';
    case 'MAX':return 'Find the largest number in '+brief+'.';
    case 'MIN':return 'Find the smallest number in '+brief+'.';
    case 'SUMIF':return 'Add values in '+(c||a)+' where '+a+' meets '+b+'.';
    case 'SUMIFS':return 'Add values in '+a+' where '+b+' meets '+c+(args.length>3?' and every other condition holds.':'.');
    case 'COUNTIF':return 'Count entries in '+a+' that meet '+b+'.';
    case 'COUNTIFS':return 'Count rows where '+a+' meets '+b+(args.length>2?' and every other condition holds.':'.');
    case 'ROUND':return 'Round '+a+' to '+(/^\d+$/.test(b)?b+' decimal '+(b==='1'?'place':'places'):'the precision set by '+b)+'.';
    case 'IF':return 'Use the result selected by '+a+'.';
    case 'IFNA':return 'Use '+b+' only when '+a+' returns #N/A.';
    case 'IFERROR':return 'Use '+b+' if '+a+' returns an error.';
    case 'AND':return 'Check whether every condition is true.';
    case 'OR':return 'Check whether any condition is true.';
    case 'XLOOKUP':return 'Look for '+a+' in '+b+' and return the corresponding value from '+c+(d?' or '+d+' if missing.':'.');
    case 'VLOOKUP':return 'Look for '+a+' in the first column of '+b+' and return column '+c+' from the matching row.';
    case 'HLOOKUP':return 'Look for '+a+' in the first row of '+b+' and return row '+c+' from the matching column.';
    case 'MATCH':case 'XMATCH':return 'Find the position of '+a+' in '+b+'.';
    case 'INDEX':return 'Read '+a+' at '+[b&&'row '+b,c&&'column '+c].filter(Boolean).join(', ')+'.';
    case 'FILTER':return 'Keep the rows or columns of '+a+' selected by '+b+'.';
    case 'UNIQUE':return 'Select unique '+(b==='TRUE'||b==='1'?'columns':'rows')+' from '+a+(c==='TRUE'||c==='1'?' that occur exactly once.':'.');
    case 'SORT':case 'SORTBY':return 'Sort '+a+(b?' using '+b:'')+'.';
    case 'SEQUENCE':return 'Generate a '+(a||1)+' × '+(b||1)+' sequence, starting at '+(c||1)+' with step '+(d||1)+'.';
    case 'LET':return 'Use the local names '+agentText(args.filter((_,i)=>i%2===0&&i<args.length-1).join(', '),96)+' in the final expression.';
    case 'EDATE':return 'Shift the date in '+a+' by the number of months in '+b+'.';
    case 'EOMONTH':return 'Find the last day of the month '+b+' months from '+a+'.';
    case 'DATE':return 'Build a date from year '+a+', month '+b+' and day '+c+'.';
    case 'TEXT':return 'Format '+a+' as text using '+b+'.';
    case 'PMT':return 'Calculate a payment at rate '+a+' over '+b+' periods for '+c+'.';
    case 'SUMPRODUCT':return args.length===1?'Sum entries in '+a+'.':'Multiply corresponding entries and add the products.';
  }
  const info=builtInFunctions.get(name);
  return info?agentText(info.description,210):'Evaluate '+agentText(name,100)+'.';
}
function explainChoice({name,test,branch}){
  if(name==='IF'){
    if(branch===4)return 'The array contains both true and false tests. Use the matching result for each position.';
    if(branch===5)return 'No position produced a true or false test.';
    if(branch===0)return 'The test is false. The omitted alternative returns FALSE.';
    return branch===2?'The test is true. Use the second argument.':'The test is false. Use the third argument.';
  }
  if(branch===4)return 'The array needs a fallback for at least one position.';
  if(branch===1)return 'Keep the first result. No fallback was used.';
  return name==='IFNA'?'The first result was #N/A. Use the fallback.':'The first result was an error. Use the fallback.';
}

function explanationInput(scope,first,last){
  const head=auditPoint(first),tail=auditPoint(last);
  const point=scope.at(head.i,head.x,head.y);
  const address=point.address+(first===last?'':':'+tail.addr);
  const source={address};
  if(first===last){
    source.result=agentValue(point);
    if(auditSource(first))source.formula=true;
  }else{
    source.rows=tail.y-head.y+1;
    source.columns=tail.x-head.x+1;
  }
  const table=tableAt(head.x,head.y,head.s);
  if(table&&table.range[0]<=head.x&&table.range[2]>=tail.x&&table.range[3]>=tail.y&&
      head.x===tail.x&&table.header&&scope.visible(head.i,head.x,table.range[1])){
    source.field=agentText(table.columns[head.x-table.range[0]].name,72);
  }
  return source;
}
function explanationStep(event,point){
  const {source,name,operator,values,branch}=event;
  if(branch!=null)return {kind:'decision',source:agentText(event.test,200),name,
    description:explainChoice(event),choice:branch===4?'array':branch===0?'default':branch===5?'none':branch};
  const target=event.target;
  let description,kind;
  if(operator){kind='operator';description=explainOperator(event)}
  else if(name){kind='function';description=explainCall(event)}
  else if(target<book.sheets.length*tabStride){
    const {i,x,y}=auditPoint(target);
    kind='read';description='Read '+agentAddress(i,x,y)+'.';
  }else if(event.final){kind='result';description='Return the result in '+point.address+'.'}
  else{kind='value';description='Use the value of '+agentText(source,112)+'.'}
  const first=values[0],rows=first.height,columns=first.width;
  const text=stepSummary(event);
  return {kind,source:agentText(source,200),description:agentText(description,250),
    ...(name?{name}:{}),...(operator?{operator}:{}),
    ...(event.final?{final:true}:{}),...(rows*columns>1?{rows,columns}:{}),
    ...(first.type===16?{error:first.text}:{}),
    result:agentText(text,140),...(text.length>140||rows*columns>values.length?{sample:true}:{})};
}
function explainFormula(scope,address){
  agentRequire(scope.formulas,'Grant formula access to explain a cell.');
  const point=scope.point(address),formula=auditSource(point.id);
  agentRequire(formula,'Select a visible formula to explain.');
  const result=agentValue(point);
  const report={address:point.address,source:agentText(formula,512),...(formula.length>512?{sourceClipped:true}:{}),result};
  const limited=note=>({...report,limited:true,note,inputs:[],steps:[]});
  if(model.pendingCalculation?.size)return limited('Recalculate pending edits before inspecting this formula.');
  const state=formulaSteps(point.id,true);
  if(state.clipped)return limited('The evaluation exceeded the step or reference limit.');
  if(!explanationAllowed(scope,point,state))
    return limited('Intermediate values are unavailable for hidden or ungranted references, custom names and certain dynamic or external functions.');
  const last=state.steps.at(-1)?.values[0],value=model.getCell(point.i,point.y+1,point.x+1);
  if(!last||!value||value.type!==last.type||value.text!==last.text)
    return limited('The independent calculation differs from the displayed result. Recalculate before reviewing the steps.');
  const inputs=[],seen=new Set();
  for(const [first,last] of state.reads){
    const key=first+'/'+last;
    if(!seen.has(key)){inputs.push(explanationInput(scope,first,last));seen.add(key)}
  }
  const steps=state.events.map(event=>explanationStep(event,point));
  return {...report,limited:false,inputs,steps};
}
function agentExplain(scope,{address,offset=0,limit=12}){
  const {steps,inputs,...info}=explainFormula(scope,address);
  const page=agentPage(steps,{offset,limit});
  return {...info,inputs:inputs.slice(0,12),inputCount:inputs.length,...page};
}
