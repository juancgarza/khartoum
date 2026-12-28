"use strict";
const solverClose=(a,b)=>Number.isFinite(a)&&Number.isFinite(b)&&Math.abs(a-b)<=1e-7*Math.max(1,Math.abs(a),Math.abs(b));
const solverLabel=rel=>solverRelations.find(([k])=>k===rel)[1];
function solverRead(calc,c,blank=false){
  const cell=calc.getCell(c.i,c.y+1,c.x+1);
  if(blank&&!cell)return null;
  if(cell?.type!==1||!Number.isFinite(+cell.text))throw Error('Expected a number in '+c.label+'.');
  return +cell.text;
}
function solverChecks(spec,answer,calc){
  const {inputs,objective,task,rows}=spec;
  const value=solverRead(calc,objective);
  if(!solverClose(value,answer.value)||task.direction===3&&!solverClose(value,task.goal))
    throw Error('The objective changed on recalculation. Check for volatile formulas or conditional filters.');
  inputs.forEach((input,j)=>{
    const x=solverRead(calc,input),domain=task.domains[j];
    if(!solverClose(x,answer.x[j])||task.nonnegative&&x<0||domain&&!Number.isInteger(x)||domain===2&&x!==0&&x!==1)
      throw Error(input.label+' no longer matches the proposed decision.');
  });
  return rows.map(({left,relation,right,number},j)=>{
    const v=solverRead(calc,left),limit=right?solverRead(calc,right):number;
    const binding=solverClose(v,limit),gap=(limit-v)*(2-relation);
    if(!binding&&(relation===2||gap<0))throw Error('Constraint '+(j+1)+' changed on recalculation. Review '+left.label+'.');
    return {label:left.label,other:right?.label,relation,value:v,limit,slack:binding?0:gap,binding,price:answer.dual?.prices[j]};
  });
}
function checkSolverSource({source,spec,index}){
  if(book.index!==index||model.solverSource(spec.task)!==source)
    throw Error('The worksheet changed. Solve again before accepting these results.');
}
async function solverTrial(options,signal){
  const spec=prepareSolver(options),index=book.index;
  const source=model.solverSource(spec.task),now=Date.now()/86400000+25569;
  const rawResult=await calculateInWorker(source,now,signal,'Solver');
  const state={spec,index,source};
  checkSolverSource(state);
  const answer=model.solverResult(spec.task,rawResult),trial=trialModel();
  const updates=spec.inputs.map(({x,y,address},j)=>{
    const numeric=answer.x[j],percent=!decimalFormat(styleAt(x,y))&&raw(x,y).trim().endsWith('%');
    const v=percent&&Number.isFinite(numeric*100)?String(numeric*100)+'%':String(numeric);
    trial.setUserInput(index,y+1,x+1,v);
    return {x,y,v,address};
  });
  trial.calculate(now);
  validationSnapshot(updates,trial);
  const details=solverChecks(spec,answer,trial);
  return {...state,answer,trial,updates,details};
}
// Keep source precision for writeback. Limit the noise of numerical
// derivatives in General-format previews without overriding typed formats.
function solverPreview(calc,c,answer){
  const text=trialText(calc,c.address,c.i);
  if(!text||!answer.nonlinear||!Number.isFinite(+text))return text;
  const style=book.sheets[c.i].styles[c.address]||EMPTY_STYLE;
  if(decimalFormat(style))return text;
  return Number(text).toLocaleString('en-US',{maximumSignificantDigits:8});
}
function solverProgress(answer){
  if(answer.nonlinear)return answer.iterations+' iterations · '+answer.evaluations+' evaluations';
  return answer.nodes+' subproblem'+(answer.nodes===1?'':'s')+' · '+answer.pivots+' pivots';
}
function solverReport({spec,answer,details}){
  const {inputs,task,objective}=spec,extra=answer.dual;
  const direction=solverDirections.find(([k])=>k===task.direction)[1];
  const method=answer.nonlinear?'Nonlinear SQP':extra?'Simplex LP':task.domains.some(Boolean)?'Mixed integer':'Target';
  const subtitle=current().name+' · '+method+' · '+solverProgress(answer);
  const r=toolReport({tool:'solver'},{caption:subtitle});
  const {line,band,dest}=r;
  dest.widths={0:174,1:149,2:148,3:149,4:163,5:142,6:150};
  band(4,'Objective',6,'main');
  line(5,['Cell','Action','Original','Final',...task.direction===3?['Target']:[]],'head');
  line(6,[excelLiteral(objective.label),direction,solverRead(model,objective),answer.value,...task.direction===3?[task.goal]:[]],
    ['label','text','number','focus']);
  band(8,'Changing cells',6,'main');
  line(9,['Cell','Domain','Original','Final',...extra?['Reduced cost']:[]],'head');
  inputs.forEach((c,j)=>{
    const type=['Continuous','Integer','Binary'][task.domains[j]];
    line(j+10,[c.label,type,solverRead(model,c,true),answer.x[j],...extra?[extra.reduced[j]]:[]],
      ['label','text','number','focus']);
  });
  const first=12+inputs.length;
  band(first-1,'Constraints',6,'main');
  line(first,['Cell','Relation','Final','Limit','Status','Slack',...extra?['Shadow price']:[]],'head');
  details.forEach(({label,relation,value,limit,binding,slack,other,price},j)=>{
    const row=first+1+j;
    line(row,[excelLiteral(label),excelLiteral(solverLabel(relation)),value,limit,binding?'Binding':'Not binding',slack,...extra?[price]:[]],
      ['label','text','number','number','text','focus']);
    if(other)dest.notes['D'+row]='Limit at the solution from '+other;
  });
  if(extra){
    dest.notes.E9='Change in the objective per unit at the current variable bound, with this optimal basis.';
    dest.notes['G'+first]='Marginal change in the objective per unit increase on the right side, with this optimal basis.';
  }
  band(first+details.length+2,'Snapshot of the accepted solution. Solve again after editing the model.',6,'tag');
  return r.finish();
}
function applySolver(result,{report=false,scenario='',save=true}={}){
  checkSolverSource(result);
  const {spec,answer,updates}=result;
  if(report&&book.sheets.length>=maxSheets)throw Error('Make room for another sheet before creating a report.');
  const output=report?solverReport(result):null;
  const s=current(),item=scenario?{name:scenario,inputs:updates.map(({address,v})=>({address,value:v}))}:null;
  if(item)checkScenario(item,new Set((s.scenarios||[]).map(c=>c.name.toUpperCase())));
  change(()=>{
    if(save)setSolverNames(spec);
    for(const {x,y,v} of updates)set(x,y,v);
    if(item){
      (s.scenarios??=[]).push(item);
      s.scenarioIndex=s.scenarioShown=s.scenarios.length-1;
      if(spec.objective.i===book.index)s.scenarioResults=[spec.objective.address];
    }
    if(output)book.sheets.push(output);
  },false,null,()=>solverChecks(spec,answer,model));
  if(output)switchTo(book.sheets.length-1);
  notice('Solution applied · '+spec.objective.label+' = '+solverPreview(model,spec.objective,answer));
}
