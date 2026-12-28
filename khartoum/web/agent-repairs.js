'use strict';
// A repair request identifies a range and a list of cells. It cannot
// supply a formula, script, source address, table definition or value.
const repairPlanType='khartoum.formula-repairs/v1';
const repairFunctions=new Set(('ABS AVERAGE COUNT COUNTA INT MAX MIN MOD PRODUCT ROUND ROUNDDOWN '+
  'ROUNDUP SIGN SQRT SUM SUMSQ TRUNC IF IFERROR AND OR NOT').split(' '));
function repairReferences(scope,i,x,y,text,table){
  // Keep this deliberately small. Restrict a repair to local arithmetic,
  // visible references and single fields of the current table row.
  if(text.length>320||!text.startsWith('='))return false;
  const expr=mapStructured(text.slice(1),token=>{
    if(!table||token.external||token.field||token.name&&token.name.toUpperCase()!==table.name.toUpperCase())return '?';
    const parts=selectorTerms(token.spec);
    if(parts.length!==2||parts[0].section!=='#THIS ROW'||!parts[1].column)return '?';
    const label=parts[1].column;
    const col=table.columns.findIndex(c=>c.name.toUpperCase()===label.toUpperCase());
    if(col<0||!scope.visible(i,table.range[0]+col,table.range[1]))return '?';
    const canonical=rowHeading(label);
    if(token.spec!==canonical&&token.spec!==excelTableSelector({name:'',spec:canonical}))return '?';
    return ref(table.range[0]+col,y);
  });
  // Expression tokens must cover the entire input, including text between
  // addresses. In particular names, links and qualified addresses are not
  // alternate ways to point the calculation at ungranted data.
  const lex=/ +|(\$?[a-z]{1,3}\$?[1-9]\d{0,6}(?::\$?[a-z]{1,3}\$?[1-9]\d{0,6})?)|([a-z]+)(?= *\()|(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?|[,+*/%^=<>()-]/iy;
  let references=0;
  while(lex.lastIndex<expr.length){
    const m=lex.exec(expr);
    if(!m)return false;
    if((m[1]&&/^ *\(/.test(expr.slice(lex.lastIndex)))||(/[a-z\d$]/i.test(m[0][0])&&m.index>0&&/[a-z\d$.]/i.test(expr[m.index-1])))return false;
    if(m[2]){
      const name=m[2].toUpperCase();
      if(!repairFunctions.has(name)||book.names?.some(n=>n.name.toUpperCase()===name))return false;
    }
    if(!m[1])continue;
    const addresses=m[1].replaceAll('$','').toUpperCase().split(':');
    if(!addresses.every(isA1Address))return false;
    const [[l,t],[r,d]=[l,t]]=addresses.map(position);
    if(r<l||d<t||references+(r-l+1)*(d-t+1)>512)return false;
    for(let row=t;row<=d;row++)for(let col=l;col<=r;col++){
      if(col===x&&row===y||!scope.visible(i,col,row))return false;
      references++;
    }
  }
  return references>0;
}
function repairCandidate(scope,scan,row){
  const {i,x,y,cell,kind}=row,s=book.sheets[i],address=agentAddress(i,x,y),key=ref(x,y);
  const table=tableAt(x,y,s);
  if(row.conflict)return {reason:'Rows and columns disagree. Choose one direction.'};
  if(!editableCell(s,x,y))return {reason:'Protected cell.'};
  const linked=s.workbookSource?.areas?.some(area=>inRect(x,y,area))||s.query&&x<s.query.width&&y<s.query.height;
  if(linked||table?.queryName||s.runs?.[key]||s.readings?.[key]||s.links?.[key]||s.arrayTargets?.[key]?.[0]||
      sheetCellStyle(s,x,y).choices?.length||validationAt(x,y,s))
    return {reason:'Review this linked, formatted or validated entry directly.'};
  if(row.pairs.flat().some(id=>tableAt(...scan.coords(id),s)!==table))
    return {reason:'The pattern crosses a table boundary.'};
  const text=scan.candidate(row),before=s.rows[y]?.[x]??'';
  if(kind==='missing'&&before||before.length>320||!text||!repairReferences(scope,i,x,y,text,table))
    return {reason:'Review this formula directly. Repairs support simple arithmetic with accessible local references.'};
  if(table){
    const column=table.columns[x-table.range[0]],start=tableBody(table)[1];
    if(column.formula&&translated(column.formula,0,y-start)!==text)
      return {reason:'The calculated column has another formula.'};
  }
  return {i,x,y,address,kind,before,value:text,text,pairs:agentPatternSources(scan,row)};
}
function agentRepairTrial(scope,{range,axis,addresses,watch=[]}){
  agentRequire(scope.formulas,'Formula access is required to preview repairs.');
  agentCheckCalc();
  const scan=agentPatternScan(scope,{range,axis});
  const wanted=addresses.map(address=>scope.point(address));
  agentRequire(new Set(wanted.map(p=>p.id)).size===wanted.length,'Choose each formula once.');
  const edits=wanted.map(p=>{
    const row=scan.findings.find(r=>r.i===p.i&&r.x===p.x&&r.y===p.y);
    agentRequire(row,'A selected cell is no longer a visible exception between matching formulas.');
    const edit=repairCandidate(scope,scan,row);
    agentRequire(!edit.reason,edit.reason);
    return edit;
  });
  const peers=new Set(edits.flatMap(e=>e.pairs.flat()));
  agentRequire(!edits.some(e=>peers.has(e.address)),'Do not replace another repair’s supporting formula in the same step.');
  const test=trialModel([scan.i]);
  // A normal edit clears a legacy implicit-intersection marker. Isolate it
  // here too so the live map is untouched by the preview.
  test.arrayTargets=test.arrayTargets.slice();
  test.arrayTargets[scan.i]=new Map(test.arrayTargets[scan.i]);
  for(const e of edits){
    test.arrayTargets[e.i].delete(cellKey(e.y+1,e.x+1));
    test.setUserInput(e.i,e.y+1,e.x+1,e.text);
  }
  test.calculate(model.lastCalculation);
  for(const p of edits){
    const cell=test.getCell(p.i,p.y+1,p.x+1);
    agentRequire(cell&&[1,4].includes(cell.type)&&!cell.array&&!cell.blocked&&scope.visible(p.i,p.x,p.y,test),
      'Each repaired cell must produce one visible number or logical result.');
    agentRequire(!agentValue(p).clipped,'Review longer original values directly.');
  }
  const outputs=agentWatchedResults(scope,test,agentWatch(scope,watch));
  return {test,edits,outputs,range:scan.range,axis:scan.axis};
}
function agentRepairPlan(trial){
  const scalar=({type,value})=>({type,value});
  return {format:repairPlanType,workbook:book.name,range:trial.range,axis:trial.axis,
    edits:trial.edits.map(e=>({address:e.address,kind:e.kind,neighbors:e.pairs,from:e.before,to:e.text,
      before:scalar(agentValue(e)),after:scalar(agentValue(e,trial.test))})),
    watch:trial.outputs.map(({address,before,after})=>({address,from:scalar(before),to:scalar(after)}))};
}
function agentPreviewRepairs(scope,args){
  const trial=agentRepairTrial(scope,args);
  return {proposal:agentRepairPlan(trial),outputs:trial.outputs,...agentDiff(scope,trial.test),notes:agentWarnings(scope)};
}
