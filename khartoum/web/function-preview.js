'use strict';
// Probe an isolated draft. A change to a field aborts the preceding worker.
// The current cell in the draft is replaced too, so a circular reference
// cannot accidentally read the answer from the last committed formula.
async function previewFunction({i,x,y},text,args,signal){
  const formula=canonicalFormula(text,x,y);
  const draft=Object.create(model);
  draft.inputs=model.inputs.slice();
  draft.inputs[i]=new Map(model.inputs[i]);
  draft.names=model.names.slice();
  draft.fieldSources=new Set(model.fieldSources);
  injected.set(draft,{existing:new Set(draft.names.map(n=>n.name.toUpperCase())),added:new Set()});
  installAdapters(draft,formula);
  draft.setUserInput(i,y+1,x+1,formula);
  const source=draft.sourceLines().join('\n');
  if(source.length>32*1024*1024)throw Error('This workbook is too large for an automatic preview.');
  const prefix='\nU'+auditId(i,x,y)+'\t',body=prefix+packField(formula.slice(1));
  let extra='';
  const slots=[];
  for(const [k,arg] of args.entries()){
    if(!arg.trim()||slots.length>=24)continue;
    extra+=prefix+packField(canonicalFormula('='+arg,x,y).slice(1));
    slots.push(k);
  }
  async function probe(fields){
    const lines=await calculateInWorker(source+body+fields,model.lastCalculation,signal,'Formula preview');
    const results=[[]],values=[];
    for(const row of bloodResults(lines)){
      const index=row.id-probeBase;
      if(!Number.isInteger(index)||index<0||index>slots.length)throw Error('Unexpected preview response.');
      (results[index]??=[]).push(row);
    }
    if(!results[0].length)throw Error('No preview available.');
    for(const [j,k] of slots.entries())values[k]=results[j+1];
    return {result:results[0],values};
  }
  try{return await probe(extra)}
  catch(e){
    // A large range can exceed the size limit for probes even if it
    // contributes to just one number, for example SUM(A:A).
    if(!extra||signal.aborted)throw e;
    return probe('');
  }
}
function argumentSample(values){
  if(!values?.length)return '';
  const {width,height}=values[0];
  const body=localExpression(stepSummary({values:values.slice(0,4)}));
  return (width*height>1?height+' × '+width+'  ':'')+(body.length>135?body.slice(0,132)+'…':body);
}
function showFunctionResult(root,values){
  const {width,height,type}=values[0],rows=Math.min(4,height),cols=Math.min(5,width);
  if(width*height===1){
    const main=element('b',type===16?'formula-error':'',localExpression(stepText(values[0])));
    root.replaceChildren(main);
    if(type===16&&errorsByValue[values[0].text])root.append(element('small','',errorsByValue[values[0].text]));
    return;
  }
  const grid=element('div','result-cells');
  grid.style.gridTemplateColumns='repeat('+cols+',minmax(0,1fr))';
  for(let y=0;y<rows;y++)for(let x=0;x<cols;x++){
    const value=values[y*width+x];
    const cell=element('span',value?.type===16?'formula-error':'',value?localExpression(stepText(value)):'');
    cell.title=cell.textContent;grid.append(cell);
  }
  root.replaceChildren(element('b','',height+' rows × '+width+' columns'+(height>rows||width>cols?' · preview':' ')),grid);
}
