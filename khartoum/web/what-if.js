"use strict";
// A data table owns the interior of its range. Headers and trial input cells
// stay editable. The engine receives an ordinary formula plus a W record.
function whatIfBody({range:[l,t,r,d]}){return [l+1,t+1,r,d]}
function whatIfFormula({row,column}){
  const abs=v=>v?absolute(...position(v)):'';
  return '=TABLE('+abs(row)+','+abs(column)+')';
}
function whatIfAt(x=a.x,y=a.y,headers=false){
  return current().whatIf?.find(entry=>inRect(x,y,headers?entry.range:whatIfBody(entry)));
}
function whatIfAddress(value){
  const v=value.trim();
  if(!isA1Address(v))throw Error('Enter one cell address, such as B3.');
  return v.replaceAll('$','').toUpperCase();
}
function inputAddress(value){
  const {i,range:[l,t,r,d]}=sourceArea(value);
  if(i!==book.index||l!==r||t!==d)throw Error('Choose one input cell on this worksheet.');
  return ref(l,t);
}
function checkWhatIf(entry){
  if(!Array.isArray(entry?.range)||entry.range.length!==4)throw Error('Invalid data table range.');
  const {row,column,range:[l,t]}=entry;
  if(l<0||t<0)throw Error('Include the header row and column.');
  safeArea(...whatIfBody(entry));
  if(!row&&!column)throw Error('Enter a row input cell, a column input cell or both.');
  if(row===column)throw Error('Use two different input cells.');
  for(const v of [row,column]){
    if(v==='')continue;
    if(typeof v!=='string'||v!==whatIfAddress(v))throw Error('Invalid data table input.');
    if(inRect(...position(v),entry.range))throw Error('Choose an input outside the data table.');
  }
}
function validateWhatIf(s){
  if(s.whatIf!=null&&!Array.isArray(s.whatIf))throw Error('Invalid data tables.');
  let count=0;
  for(const entry of s.whatIf||[]){
    checkWhatIf(entry);
    const [x,y,r,d]=whatIfBody(entry);
    if(s.rows[y]?.[x]!==whatIfFormula(entry))throw Error('Missing formula for data table '+ref(x,y)+'.');
    if(s.whatIf.some(p=>p!==entry&&overlap(whatIfBody(p),entry.range)))throw Error('Overlapping data tables.');
    count+=(r-x+1)*(d-y+1);
  }
  if(count>1500000)throw Error('This worksheet has too many data table results.');
  validateScenarios(s);
}
function moveWhatIf(s,horizontal,index,last,remove,shiftedRange,convert,span){
  const map=value=>{
    const cell=convert(...position(value));
    if(!cell)throw Error('Remove the dependent input from What-if analysis before deleting it.');
    return ref(...cell);
  };
  if(s.whatIf)s.whatIf=s.whatIf.filter(entry=>{
    const {range}=entry,i=horizontal?0:1;
    const next=shiftedRange(range);
    if(!next)return false;
    if((!span||span.touches(range))&&(remove?index<=range[i+2]&&last>range[i]:index>range[i]&&index<=range[i+2]))
      throw Error('Convert the data table to cells before changing its shape.');
    entry.range=next;
    if(entry.row)entry.row=map(entry.row);
    if(entry.column)entry.column=map(entry.column);
    put(s,next[0]+1,next[1]+1,whatIfFormula(entry));
    return true;
  });
  for(const scenario of s.scenarios||[])for(const c of scenario.inputs)c.address=map(c.address);
  if(s.scenarioResults)s.scenarioResults=s.scenarioResults.map(map);
}

// Share immutable ranges and fork only the input maps that will change. Previews
// have their own calculated values, spill children and dependency graph.
function trialModel(changing=[book.index],source=model){
  const test=new BloodWorkbook(source.tabs);
  for(const key of ['tables','merges','arrayTargets','dataModel','r1c1','pivots','styles','layouts','readings','pictures','imageSources','responses','textFiles','savedPrices','formulaLanguage','formulaSyntax','systemLanguage','hiddenRows','dateOrder','date1904','compatibilityVersion','calendarLanguage','region','computeFilters'])
    test[key]=source[key];
  test.precisionAsDisplayed=source.precisionAsDisplayed;
  test.iteration=source.iteration;test.iterationSeeds=source.iterationSeeds;
  test.filteredRows=source.filteredRows.slice();
  test.names=source.getDefinedNameList();
  test.fieldSources=new Set(source.fieldSources);
  test.inputs=source.inputs.slice();
  for(const i of new Set(changing))test.inputs[i]=new Map(source.inputs[i]);
  test.whatIf=source.whatIf.slice();
  return test;
}
function trialText(test,address,i=book.index){
  const [x,y]=position(address),st=book.sheets[i].styles[address]||EMPTY_STYLE;
  const cell=test.getCell(i,y+1,x+1);
  return cell?.type===1?renderedValue(cell.formatted,+cell.text,st):cell?.text||'';
}
function changingCell(address){
  const [x,y]=position(address),source=raw(x,y);
  const merge=mergeAt(x,y),table=tableAt(x,y);
  if(inputText(source).startsWith('=')||model.getCellArrayStructure(book.index,y+1,x+1)!=='SingleCell'||
    whatIfAt(x,y)||pivotAt(x,y)||merge&&(x!==merge[0]||y!==merge[1])||table&&y<tableBody(table)[1])
    throw Error('Choose an editable value or blank cell instead of '+address+'.');
  return [x,y];
}
function seekInput(setCell,target,changing){
  const {i,range:[l,t,r,d]}=sourceArea(setCell);
  if(l!==r||t!==d||!model.getCellContent(i,t+1,l+1).startsWith('='))
    throw Error('Set cell must be a single formula.');
  const input=inputAddress(changing),[x,y]=changingCell(input),index=book.index;
  if(raw(x,y)&&model.getCellType(index,y+1,x+1)!==1)throw Error('Choose a number or blank cell to change.');
  const text=String(target).trim();
  if(!/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?%?$/i.test(text))throw Error('Enter a number or percentage as the goal.');
  const goal=text.endsWith('%')?+text.slice(0,-1)/100:+text;
  if(!Number.isFinite(goal))throw Error('Enter a finite goal.');
  const now=Date.now()/86400000+25569;
  const solution=model.seek(i*tabStride+cellKey(t+1,l+1),index*tabStride+cellKey(y+1,x+1),goal,now);
  const point=+solution.point;
  let value=String(point);
  if(!decimalFormat(styleAt(x,y))&&raw(x,y).trim().endsWith('%')&&Number.isFinite(point*100))
    value=String(point*100)+'%';
  const trial=trialModel();
  trial.setUserInput(index,y+1,x+1,value);
  trial.calculate(now);
  validationSnapshot([{x,y,v:value}],trial);
  const check=trial.getCell(i,t+1,l+1);
  if(check?.type!==1||!Number.isFinite(+check.text)||Math.abs(+check.text-goal)>1e-10*Math.max(1,Math.abs(goal)))
    throw Error('The solution changed on recalculation. Check volatile formulas and filters.');
  return {i,input,output:ref(l,t),value,goal,trial,actual:check.text,point};
}
function tableTrial(entry,prior){
  checkWhatIf(entry);
  const {row,column,range:[l,t,r,d]}=entry;
  const s=current(),i=book.index,addr=ref(l+1,t+1),body=whatIfBody(entry);
  if(s.whatIf?.some(p=>p!==prior&&(overlap(whatIfBody(p),entry.range)||overlap(p.range,body))))
    throw Error('That range overlaps another data table.');
  if([...(s.merges||[]),...(s.tables||[]).map(t=>t.range),...sheetPivots(s).map(p=>p.range)].some(r=>overlap(r,entry.range)))
    throw Error('Choose a range without merged cells, worksheet tables or pivots.');
  if(s.query&&overlap(entry.range,[0,0,s.query.width-1,s.query.height-1]))throw Error('Choose a range outside the query result.');
  for(const v of [row,column])if(v)changingCell(v);
  const requireFormula=(x,y)=>{
    if(!model.getCellContent(i,y+1,x+1).startsWith('='))throw Error('Enter a result formula in '+ref(x,y)+' first.');
  };
  if(row&&column)requireFormula(l,t);
  else if(column)for(let x=l+1;x<=r;x++)requireFormula(x,t);
  else for(let y=t+1;y<=d;y++)requireFormula(l,y);
  for(let y=t+1;y<=d;y++)for(let x=l+1;x<=r;x++){
    if(prior&&inRect(x,y,whatIfBody(prior)))continue;
    if(raw(x,y)||model.getCell(i,y+1,x+1))throw Error('Clear '+ref(x,y)+' first. Only the headers may contain data.');
  }
  const test=trialModel();
  test.whatIf[i]=[...model.whatIf[i].filter(t=>t!==prior),entry];
  if(prior)test.setUserInput(i,prior.range[1]+2,prior.range[0]+2,'');
  test.setUserInput(i,t+2,l+2,whatIfFormula(entry));
  test.evaluate();
  const cell=test.getCell(i,t+2,l+2);
  const [width,height]=cell?.array?.DynamicAnchor||[1,1];
  if(!cell||width!==r-l||height!==d-t)throw Error('Cannot fill '+addr+'. '+(cell?.text||'Check the table inputs.'));
  return test;
}
function saveDataTable(entry,prior){
  tableTrial(entry,prior);
  change(()=>{
    const s=current();
    if(prior)put(s,prior.range[0]+1,prior.range[1]+1,'');
    s.whatIf=[...(s.whatIf||[]).filter(t=>t!==prior),entry];
    put(s,entry.range[0]+1,entry.range[1]+1,whatIfFormula(entry));
    validateWhatIf(s);
  });
  selectRect(whatIfBody(entry),true);
}
function removeDataTable(prior,keep){
  const s=current(),[l,t,r,d]=whatIfBody(prior);
  if(!s.whatIf?.includes(prior))throw Error('Reopen this table.');
  change(()=>{
    s.whatIf=s.whatIf.filter(t=>t!==prior);
    if(!s.whatIf.length)delete s.whatIf;
    if(keep)for(let y=t;y<=d;y++)for(let x=l;x<=r;x++)put(s,x,y,copyLiteral(x,y));
    else put(s,l,t,'');
  });
}

// Cut/paste of an assumption behaves like moving the same formula reference.
// Unlike ordinary formulas neither data tables nor Excel scenarios can store
// a changing cell that has moved onto a different sheet.
function moveTrialInputs(s,bounds,x,y){
  const [l,t]=bounds;
  function move(address){
    if(!address)return address;
    const [cx,cy]=position(address);
    if(!inRect(cx,cy,bounds))return address;
    if(s!==current())throw Error('Keep what-if inputs on the same worksheet.');
    return ref(x+cx-l,y+cy-t);
  }
  for(const item of s.whatIf||[]){
    item.row=move(item.row);
    item.column=move(item.column);
  }
  for(const scenario of s.scenarios||[])for(const c of scenario.inputs)c.address=move(c.address);
  if(s.scenarioResults)s.scenarioResults=s.scenarioResults.map(move);
  validateWhatIf(s);
}
