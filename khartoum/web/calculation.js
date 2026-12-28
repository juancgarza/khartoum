"use strict";
const calculationDefaults={mode:'auto',iterate:false,count:100,delta:.001,mark:true,onSave:true};
const calculationModes=[['auto','Automatic'],['autoNoTable','Automatic except for data tables'],['manual','Manual']];
function validateCalculation(next){
  const c=next.calculation;
  if(c!=null&&([c.mark,c.onSave,c.precisionAsDisplayed].some(v=>v!=null&&typeof v!=='boolean')||!calculationModes.some(([k])=>k===c.mode)||typeof c.iterate!=='boolean'||
      !Number.isInteger(c.count)||c.count<1||c.count>32767||!Number.isFinite(c.delta)||c.delta<0))
    throw Error('Use 1–32,767 iterations and a nonnegative maximum change.');
  for(const s of next.sheets)if(s.iterationSeeds!=null){
    const used=new Set();
    if(!Array.isArray(s.iterationSeeds))throw Error('Invalid loop starting values.');
    for(const item of s.iterationSeeds){
      if(!Array.isArray(item)||item.length!==3)throw Error('Invalid loop starting value.');
      const [id,type,text]=item;
      if(!Number.isInteger(id)||id<0||id>=tabStride||used.has(id)||typeof text!=='string'||
         ![1,2,4].includes(type)||type===1&&!numeric(text)||type===4&&!['TRUE','FALSE'].includes(text))
        throw Error('Invalid loop starting value.');
      used.add(id);
    }
  }
}
function configureCalculation(m){
  m.calculationMode=book.calculation?.mode||'auto';
  m.precisionAsDisplayed=book.calculation?.precisionAsDisplayed===true;
  if(!book.calculation?.iterate)return;
  m.iteration=book.calculation;
  m.iterationSeeds=book.sheets.map(s=>s.iterationSeeds);
}
function rememberCalculation(){
  if(!model.iteration)return;
  const next=book.sheets.map(()=>[]);
  for(const id of model.iterationReport?.members||[]){
    const i=Math.floor(id/tabStride),key=id%tabStride,cell=model.results[i].cells.get(key);
    if(cell&&[1,2,4].includes(cell.type))next[i].push([key,cell.type,cell.text]);
  }
  model.iterationSeeds=next;
  next.forEach((v,i)=>{
    if(v.length)book.sheets[i].iterationSeeds=v;
    else delete book.sheets[i].iterationSeeds;
  });
}
function shiftIterationSeeds(s,convert){
  if(!s.iterationSeeds)return;
  s.iterationSeeds=s.iterationSeeds.flatMap(([id,type,text])=>{
    const p=convert(id%maxCols,Math.floor(id/maxCols));
    return p?[[p[1]*maxCols+p[0],type,text]]:[];
  });
}
function readCalculation(xml,warnings){
  const node=firstTag(xml,'calcPr');
  if(!node)return;
  const displayed=['0','false'].includes(attr(node,'fullPrecision')?.toLowerCase());
  if(displayed)warnings.add('Precision as displayed is on. Calculations use rounded values. Save a Khartoum backup before Excel export.');
  const n=attr(node,'iterateCount'),d=attr(node,'iterateDelta');
  const mode=attr(node,'calcMode')||'auto',iterate=flag(node,'iterate');
  if(!iterate&&mode==='auto'&&!n&&!d&&!displayed)return;
  const options={mode,iterate,...(displayed?{precisionAsDisplayed:true}:{}),count:n?+n:100,delta:d?+d:.001,mark:true,onSave:!node.hasAttribute('calcOnSave')||flag(node,'calcOnSave')};
  try{validateCalculation({calculation:options,sheets:[]});return options}
  catch{warnings.add('invalid calculation settings')}
}
function readIterationSeed(s,x,y,type,value,hasValue){
  if(!hasValue)return;
  let tag,text=value;
  if(type==='b'){tag=4;text=['1','true'].includes(value)?'TRUE':'FALSE'}
  else if(type==='str'){tag=2;text=readExcelString(value)}
  else if((type===''||type==='n')&&numeric(value)){
    tag=1;
  }else return;
  (s.iterationSeeds??=[]).push([y*maxCols+x,tag,text]);
}
function excelCalculation(valuesOnly){
  const options={calcId:191029,fullCalcOnLoad:valuesOnly?0:1};
  if(book.r1c1)options.refMode='R1C1';
  const calc=book.calculation;
  if(!calc||valuesOnly)return options;
  return {...options,...(calc.precisionAsDisplayed?{fullPrecision:0}:{}),calcMode:calc.mode,calcOnSave:+(calc.onSave!==false),fullCalcOnLoad:calc.mode==='manual'?0:1,
    iterate:+calc.iterate,iterateCount:calc.count,iterateDelta:calc.delta};
}
function iterationSummary(report){
  if(!report)return 'No circular references found.';
  const message=report.status===1?'Converged':report.status===2?'Work limit reached':'Iteration limit reached';
  return message+' · '+report.passes+' pass'+(report.passes===1?'':'es')+' · '+report.members.length+
    ' circular cell'+(report.members.length===1?'':'s')+(report.delta<1e300?' · Last change '+Number(report.delta.toPrecision(6)):'');
}
function showCalculationStatus(){
  const button=$('calculation'),report=model.iterationReport;
  const pending=model.pendingCalculation?.size||0,mode=model.calculationMode;
  button.hidden=!report&&mode==='auto'&&!model.precisionAsDisplayed;
  if(button.hidden)return;
  const warning=report&&report.status!==1;
  button.classList.toggle('unsettled',warning||pending>0);
  const normal=mode==='manual'?'Manual':mode==='autoNoTable'?'Partial':report?report.passes+' iterations':'As displayed';
  button.textContent=warning?'Did not converge':pending?'Calculate · '+pending:normal;
  button.title=(pending?pending+' values waiting for F9. ':'')+(report?iterationSummary(report):'Calculation options')+
    (model.precisionAsDisplayed?' · Precision as displayed is on':'');
}
function recalculateWorkbook(){
  model.evaluate();resetValues();render();save();
  notice(model.iterationReport?iterationSummary(model.iterationReport):'Recalculated workbook');
}
function calculationPanel(previewPrecision=false){
  const prior=book.calculation||calculationDefaults;
  const mode=selectInput('Workbook calculation',calculationModes,prior.mode);
  const mark=checkBox('Mark values waiting for recalculation',prior.mark!==false);
  const onSave=checkBox('Recalculate before Excel export',prior.onSave!==false);
  const help=element('p','');
  const iterate=checkBox('Enable iterative calculation',prior.iterate);
  const count=textInput('Maximum iterations',prior.count,'number'),delta=textInput('Maximum change',prior.delta,'number');
  count.min='1';count.max='32767';delta.min='0';delta.step='any';
  const limits=group(labelled('Maximum iterations',[count]),labelled('Maximum change',[delta]));
  const reset=checkBox('Restart circular formulas at zero');
  const precision=checkBox('Set precision as displayed',prior.precisionAsDisplayed===true);
  const settings=()=>{
    const enabled=iterate.el.checked;
    const options={mode:mode.value,...(precision.el.checked?{precisionAsDisplayed:true}:{}),mark:mark.el.checked,onSave:onSave.el.checked,iterate:enabled,
      count:enabled?+count.value:prior.count,delta:enabled?delta.valueAsNumber:prior.delta};
    validateCalculation({sheets:[],calculation:options});
    return options;
  };
  const p=panel('Calculation options','Apply',()=>{
    const options=settings(),review=rounding.review();
    change(()=>{
      book.calculation=options;
      if(reset.el.checked||!options.iterate)for(const s of book.sheets)delete s.iterationSeeds;
    },false,null,null,review?.now,review?.replay);
    if(options.iterate)notice(iterationSummary(model.iterationReport));
  });
  p.dialog.classList.add('calculation-panel');
  const rounding=precisionControl(p,precision,prior,settings,reset.el);
  p.content.append(labelled('Workbook calculation',[mode]),help,mark.row,onSave.row,iterate.row,element('p','','Turn on iteration only for circular references you intend to keep.'),
    limits,reset.row,rounding.section);
  const refresh=()=>{
    limits.hidden=reset.row.hidden=!iterate.el.checked;
    count.disabled=delta.disabled=!iterate.el.checked;
    onSave.row.hidden=mark.row.hidden=mode.value==='auto';
    help.textContent=mode.value==='auto'?'Update formulas after each edit.':
      (mode.value==='manual'?'Hold existing formula results after editing cells. ':'Only what-if data tables wait. ')+
      'F9 calculates the workbook. Shift+F9 calculates this sheet. Structural changes recalculate the workbook.';
  };
  iterate.el.onchange=mode.onchange=refresh;refresh();
  const report=model.iterationReport;
  if(report?.members.length){
    const list=element('div','relations');
    for(const id of report.members.slice(0,100)){
      const tab=Math.floor(id/tabStride),key=id%tabStride;
      const label=sheetPrefix(book.sheets[tab].name)+ref(key%maxCols,Math.floor(key/maxCols));
      const btn=action(label,()=>{p.dialog.close();goTo(label)},'relation');
      btn.disabled=!!book.sheets[tab].hidden;
      btn.append(element('small','',model.results[tab].cells.get(key)?.formatted));
      list.append(btn);
    }
    p.content.append(element('small',report.status===1?'':'problem',iterationSummary(report)),list);
  }
  const calculate=(label,fn)=>action(label,()=>{p.dialog.close();attempt(fn)},'outline');
  p.footer.prepend(calculate('Calculate now',recalculateWorkbook),calculate('Calculate sheet',calculateActiveSheet));
  p.open(mode);
  if(previewPrecision===true)rounding.previewChange();
}
