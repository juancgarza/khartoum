"use strict";
function placeAnalysis(s,anchor,options){
  if(!anchor){
    add(s);select(0,0);return;
  }
  const [dx,dy,r,d]=rangeOf(anchor);
  if(dx!==r||dy!==d)throw Error('Select a single output cell on the current sheet.');
  const target=current(),width=1+Math.max(...Object.keys(s.widths).map(Number)),height=s.rows.length;
  const area=[dx,dy,dx+width-1,dy+height-1];
  safeArea(...area);
  const special=[...(target.merges||[]),...usedBounds(target).spills,
    ...(target.tables||[]).map(t=>t.range),...(target.whatIf||[]).map(p=>p.range),...sheetPivots(target).map(p=>p.range)];
  if(target.query)special.push([0,0,target.query.width-1,target.query.height-1]);
  if(special.some(source=>overlap(source,area)))throw Error('Use an empty area outside tables, arrays, pivots and merged cells.');
  for(let y=dy;y<dy+height;y++)for(let x=dx;x<dx+width;x++)
    if(raw(x,y)||target.notes?.[ref(x,y)]||target.threads?.[ref(x,y)]||target.links?.[ref(x,y)]||sparkAt(x,y))
      throw Error('Use another output cell. '+ref(x,y)+' is occupied.');
  const sources=options.sources||(options.tool==='random'?[]:[options.source]);
  if(options.tool==='histogram'||options.tool==='random'&&options.distribution==='discrete')sources.push(options.bins);
  for(const v of sources)if(v.trim()){
    const {i,range}=sourceArea(v);
    if(i===book.index&&overlap(range,area))throw Error('Place the report outside the input range.');
  }
  change(()=>{
    for(const [x,y,text] of entries(s)){
      // Only local report addresses move. Qualified source references keep
      // their original sheet and absolute coordinates.
      const value=editReferences(text,(entry,parts,source)=>{
        if(!parts.length||source)return;
        for(const p of parts){p.column+=dx;p.row+=dy}
        return true;
      });
      set(dx+x,dy+y,value);
    }
    for(const [address,style] of Object.entries(s.styles)){
      const [x,y]=position(address);
      target.styles[ref(x+dx,y+dy)]=style;
    }
    const shift=([l,t,r,b])=>[dx+l,dy+t,dx+r,dy+b];
    for(const range of s.merges||[])(target.merges??=[]).push(shift(range));
    for(const [addr,note] of Object.entries(s.notes)){
      const [x,y]=position(addr);
      (target.notes??={})[ref(dx+x,dy+y)]=note;
    }
    for(const p of s.plots||[]){
      const [l,t,r,d]=shift(plotRange(p));
      (target.plots??=[]).push({...p,x:p.x+dx,y:p.y+dy,l,t,r,d});
    }
    if(s.consolidation)target.consolidation=s.consolidation;
    validateCharts(target);
  });
  selectRect([dx,dy,dx,dy],true);
}
function analysisPanel(){
  const table=tableAt(),area=table&&rect()[0]===rect()[2]&&rect()[1]===rect()[3]?
    [...table.range.slice(0,3),tableBody(table)[3]]:analysisArea();
  const dialog=panel('Data analysis','Create report',submit);
  dialog.dialog.classList.add('summary-panel','analysis-panel');
  const tool=selectInput('Analysis tool',analysisTools,'summary');
  const source=textInput('Input range',selectionAddress(area)),by=selectInput('Grouped by',[['columns','Columns'],['rows','Rows']]);
  const labels=checkBox('Labels in first row or column',model.getCellType(book.index,area[1]+1,area[0]+1)===2);
  const target=selectInput('Output',[['new','New worksheet'],['here','Current worksheet']]);
  const output=textInput('Top left cell');
  const check=checkBox('Include chart',true),preview=element('div','summary-sample');
  const inputs=group(labelled('Input range',[source]),labelled('Grouped by',[by]));
  const controls=element('div','analysis-controls'),metrics=element('small','analysis-size');
  const num=(label,v)=>{const field=textInput(label,v,'number');field.step='any';return field};
  const response=selectInput('Response variable',[]),alpha=num('Alpha',.05),delta=num('Hypothesized difference',0);
  const first=num('First variance',1),second=num('Second variance',1),replicates=num('Rows per sample',2);
  const constant=checkBox('Constant is zero'),residuals=checkBox('Residuals',true),pareto=checkBox('Pareto order and line');
  const inverse=checkBox('Inverse transform'),smoothing=num('Damping factor',.3),interval=num('Interval',3);
  const bins=textInput('Bin limits'),sample=selectInput('Method',[['random','Random with replacement'],['periodic','Periodic']]);
  const draws=num('Count',10),variables=num('Variables',1),distribution=selectInput('Distribution',analysisDistributions);
  const param1=num('First parameter',0),param2=num('Second parameter',1);
  const location=labelled('Top left cell',[output]);
  const hint=element('small','analysis-hint');
  const field=el=>labelled(el.getAttribute('aria-label'),[el]);
  let draft;
  function options(){
    return {tool:tool.value,source:source.value.trim(),byRow:by.value==='rows',labels:labels.el.checked,response:+response.value,
      alpha:+alpha.value,delta:+delta.value,firstVariance:+first.value,secondVariance:+second.value,
      replicates:+replicates.value,constant:!constant.el.checked,residuals:residuals.el.checked,chart:check.el.checked,
      pareto:pareto.el.checked,bins:bins.value,interval:+interval.value,smoothing:+smoothing.value,inverse:inverse.el.checked,
      periodic:sample.value==='periodic',count:+draws.value,variables:+variables.value,distribution:distribution.value,p1:+param1.value,p2:+param2.value};
  }
  function settings(){
    const method=tool.value,random=method==='random';
    controls.replaceChildren();
    inputs.hidden=labels.row.hidden=random;
    location.hidden=target.value!=='here';
    check.row.hidden=!['histogram','average','smooth','regression','fourier'].includes(method);
    hint.textContent='';
    if(method==='regression'){
      const old=response.selectedIndex;
      response.replaceChildren();
      try{for(const [j,v] of analysisInput(options()).variables.entries())response.add(new Option(v.name,j))}catch{}
      response.selectedIndex=Math.max(0,Math.min(old,response.length-1));
      controls.append(group(field(response),constant.row,residuals.row));
      hint.textContent='The other variables become predictors. Select at least two numeric columns or rows.';
    }
    if(significanceTools.includes(method)){
      const line=group(field(alpha));
      if(method==='replicated')line.append(field(replicates));
      if(['paired','pooled','welch','zTest'].includes(method))line.append(field(delta));
      if(method==='zTest')controls.append(group(field(first),field(second)));
      if(['summary','regression'].includes(method))line.append(element('small','','For 95% confidence, use 0.05.'));
      controls.append(line);
    }
    if(method==='average')controls.append(field(interval));
    if(method==='smooth')controls.append(field(smoothing));
    if(method==='histogram'){
      bins.placeholder='Automatic';
      controls.append(group(field(bins),pareto.row));
      hint.textContent='Select one numeric series. Optional bin limits are increasing upper bounds.';
    }
    if(method==='fourier'){
      controls.append(inverse.row);hint.textContent='Choose a single series with a power of two observations, up to 4,096.';
    }
    if(method==='sample'){
      controls.append(group(field(sample),field(sample.value==='periodic'?interval:draws)));
      if(sample.value!=='periodic')hint.textContent='Recalculation draws new rows. Use Paste values to keep a sample.';
    }
    if(random){
      controls.append(group(field(distribution),field(variables),field(draws)));
      const [,name,a,b]=analysisDistributions.find(row=>row[0]===distribution.value);
      if(a)controls.append(group(labelled(a,[param1]),...b?[labelled(b,[param2])]:[]));
      if(!a){bins.placeholder='Values and weights';controls.append(labelled('Values and weights',[bins]))}
      hint.textContent=name+' · '+(distribution.value==='pattern'?'A sequence with a fixed step.':'Recalculation draws new values. Use Paste values to keep a sample.');
    }
  }
  function generate(){
    const dest=makeAnalysis(options()),result=previewAnalysis(dest);
    const {i,test,errors}=result;
    if(errors.length){
      const [address,code]=errors[0];
      throw Error(code+' at '+address+' in the report. Check for constant variables, missing inputs or an undefined statistic.');
    }
    const cols=Math.min(8,Math.max(...Object.keys(dest.widths).map(Number))+1,dest.outline?.columns[0]?.[0]||Infinity);
    const rows=Math.min(9,dest.rows.length);
    preview.style.gridTemplateColumns=seq(cols).map(x=>'minmax('+Math.min(190,Math.round((dest.widths[x]||135)*.9))+'px,1fr)').join(' ');
    for(let y=3;y<rows;y++)for(let x=0;x<cols;x++){
      const c=test.getCell(i,y+1,x+1),st=dest.styles[ref(x,y)]||{};
      const v=c?.type===1?renderedValue(c.text,+c.text,st):c?.text||'';
      const td=element('span',st.color==='#ffffff'?'head':c?.type===1?'amount':'',v);
      const merge=dest.merges.find(([l,t])=>l===x&&t===y);
      if(merge){
        const span=Math.min(cols,merge[2]+1)-x;
        td.style.gridColumn='span '+span;
        x+=span-1;
      }
      td.title=v;preview.append(td);
    }
    metrics.textContent=dest.rows.length.toLocaleString('en-US')+' rows · '+(dest.plots?.length?'chart and cells':'worksheet cells');
    draft=dest;
  }
  function refresh(){
    draft=null;preview.replaceChildren();dialog.message.textContent='';metrics.textContent='';
    settings();
  }
  function show(){
    refresh();
    try{generate()}catch(e){dialog.message.textContent=e.message}
  }
  function submit(){
    if(!draft)generate();
    const anchor=target.value==='here'?output.value.trim():'';
    if(!anchor&&target.value==='here')throw Error('Choose the top left output cell.');
    placeAnalysis(draft,anchor,options());
  }
  preview.tabIndex=0;
  preview.setAttribute('role','region');preview.setAttribute('aria-label','Report preview');
  const sampleBar=group(action('Preview',show,'outline'),metrics);
  dialog.content.append(field(tool),inputs,labels.row,controls,check.row,hint,
    group(field(target),location),sampleBar,preview);
  dialog.content.oninput=e=>{
    if(e.target===distribution){
      const defaults={poisson:[3,1],bernoulli:[.5,1],binomial:[10,.5]}[distribution.value]||[0,1];
      [param1.value,param2.value]=defaults;
    }
    if([tool,source,by,labels.el,sample,distribution,target].includes(e.target))refresh();
    else{draft=null;preview.replaceChildren();metrics.textContent='';dialog.message.textContent=''}
  };
  refresh();dialog.open(tool);
}
