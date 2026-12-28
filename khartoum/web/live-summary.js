"use strict";
// A preview is a read-only calculation on a new tab in an isolated model.
// The final sheet contains one editable formula. No refresh job or second
// implementation of the grouping functions is needed.
function previewModel(){
  const i=model.tabs.length;
  if(i>=maxSheets)throw Error('Make room for another sheet before creating a summary.');
  const test=new BloodWorkbook([...model.tabs,uniqueName('Summary')]);
  test.inputs=model.inputs.concat([new Map()]);
  test.readings=model.readings.concat([{}]);
  test.layouts=model.layouts?.concat([{}]);
  test.styles=model.styles.concat([{}]);test.fieldSources=new Set(model.fieldSources);
  test.arrayTargets=model.arrayTargets;
  test.compatibilityVersion=model.compatibilityVersion;
  test.dataModel=model.dataModel;test.r1c1=model.r1c1;
  test.formulaLanguage=model.formulaLanguage;test.formulaSyntax=model.formulaSyntax;
  test.textFiles=model.textFiles;test.responses=model.responses;test.savedPrices=model.savedPrices;test.systemLanguage=model.systemLanguage;
  test.imageSources=model.imageSources;test.pictures=model.pictures?.concat([{}]);
  test.precisionAsDisplayed=model.precisionAsDisplayed;
  test.iteration=model.iteration;test.iterationSeeds=model.iterationSeeds;
  test.tables=model.tables.concat([[]]);
  test.merges=model.merges.concat([[]]);
  test.pivots=model.pivots.concat([[]]);
  test.whatIf=model.whatIf.concat([[]]);
  test.hiddenRows=model.hiddenRows.concat([[]]);
  test.filteredRows=model.filteredRows.concat([new Set()]);
  test.names=model.getDefinedNameList();test.dateOrder=model.dateOrder;test.calendarLanguage=model.calendarLanguage;test.region=model.region;test.date1904=model.date1904;
  return test;
}
function previewSummary(formula){
  const i=model.tabs.length,test=previewModel();
  test.setUserInput(i,1,1,formula);
  test.evaluate();
  const anchor=test.getCell(i,1,1);
  if(!anchor||anchor.type===16&&!anchor.array)throw Error(anchor?.text==='#CALC!'?'No records match the filter.':
    (anchor?.text||'No result')+' · Check the selected fields and source values.');
  const [width,height]=anchor.array?.DynamicAnchor||[1,1];
  return {width,height,cells:test.results[i].cells};
}
function liveSummaryPanel(){
  const source=current(),table=tableAt();
  const [l,t,r,d]=table?tableBody(table):analysisArea();
  const start=table?t:t+1,headers=table?.header!==false;
  if(l===r||start>d)throw Error('Select a table or a range with headers and at least two columns.');
  const fields=seq(r-l+1).map(j=>{
    const x=l+j,label=table?.columns[j].name||valueAt(x,t)||col(x);
    const expr=table?table.name+(headers?'[[#Headers],[#Data],['+escapeHeading(label)+']]':'['+escapeHeading(label)+']'):
      quoteSheet(source.name)+'!'+absolute(x,t)+':'+absolute(x,d);
    return {label,expr,numeric:model.getCellType(book.index,start+1,x+1)===1};
  });
  const options=fields.map(({label},j)=>[j,label]);
  const rows=selectInput('Group rows by',options,Math.max(0,fields.findIndex(f=>!f.numeric)));
  const cols=selectInput('Group columns by',[[-1,'None'],...options],-1);
  const last=fields.findLastIndex(f=>f.numeric);
  const values=selectInput('Summarize values',options,last<0?fields.length-1:last);
  const op=selectInput('Summary function',[['SUM','Sum'],['AVERAGE','Average'],['MEDIAN','Median'],['COUNT','Count numbers'],
    ['COUNTA','Count nonempty'],['MIN','Minimum'],['MAX','Maximum'],['PERCENTOF','Percent of total'],['HSTACK(COUNT,SUM)','Count and sum']],'SUM');
  const relative=selectInput('Percent of',[[2,'Grand total'],[0,'Column total'],[1,'Row total']],2);
  const totals=selectInput('Totals position',[[1,'At the end'],[-1,'At the start'],[0,'None']],1);
  const sort=selectInput('Row order',[[-2,'Highest value first'],[2,'Lowest value first'],[1,'Label A → Z'],[-1,'Label Z → A']],-2);
  const filter=selectInput('Include rows where',[[-1,'All records'],...options],-1);
  const match=selectInput('Equals',[]),filterValues=[];
  const sourceName=table?table.name:source.name+'!'+selectionAddress([l,t,r,d]);
  const badge=element('strong'),size=element('small'),sample=element('div','summary-sample');
  const formula=element('code','summary-expression'),basis=labelled('Percent of',[relative]);
  const p=panel('Live summary','Create sheet',()=>{
    const draft=calculate();
    const dest=sheet(uniqueName('Summary'),[[draft.formula]]);
    const count=draft.height*draft.width;
    dest.freezeRows=draft.headers;dest.freezeCols=1;
    dest.widths={0:164};
    const prior=source.styles[ref(l+(+values.value),start)]||{};
    const numberStyle=op.value==='PERCENTOF'?{format:'percent',decimals:1}:
      /^(SUM|AVERAGE|MIN|MAX|MEDIAN)$/.test(op.value)&&prior.format?
        {format:prior.format,decimals:prior.decimals,numFmt:prior.numFmt}:null;
    for(let x=0;x<draft.width;x++){
      if(x)dest.widths[x]=132;
      for(let y=0;y<draft.headers;y++)dest.styles[ref(x,y)]={bold:true,color:'#ffffff',bg:y===draft.headers-1?'#ae1730':'#53212b'};
      if(!x||count>30000)continue;
      if(numberStyle)for(let y=draft.headers;y<draft.height;y++)dest.styles[ref(x,y)]={...numberStyle};
    }
    add(dest);select(0,0);
    notice(draft.name+' · Edit A1 to customize this report.');
  });
  p.dialog.classList.add('summary-panel');
  function calculate(){
    const row=+rows.value,col=+cols.value,measure=+values.value;
    if(row===col)throw Error('Choose different row and column fields.');
    const pivot=col>=0,multiple=op.value.startsWith('HSTACK'),share=pivot&&op.value==='PERCENTOF';
    const name=pivot?'PIVOTBY':'GROUPBY';
    const args=[fields[row].expr];
    if(pivot)args.push(fields[col].expr);
    args.push(fields[measure].expr,op.value,headers?3:0,totals.value,sort.value);
    if(pivot)args.push(totals.value,'');
    if(+filter.value>=0){
      const value=filterValues[+match.value];
      if(value==null)throw Error('Choose a filter value.');
      args.push(fields[+filter.value].expr+'='+value);
    }else if(share)args.push('');
    if(share)args.push(relative.value);
    while(args.at(-1)==='')args.pop();
    const expression='='+name+'('+args.join(',')+')';
    const result=previewSummary(expression);
    const headerRows=Number(headers)+(pivot?1+Number(headers):0)+Number(multiple);
    return {...result,name,formula:expression,headers:headerRows};
  }
  function preview(){
    basis.hidden=cols.value==='-1'||op.value!=='PERCENTOF';
    match.disabled=filter.value==='-1';
    sample.replaceChildren();p.message.textContent='';formula.textContent='';
    p.ok.disabled=true;size.textContent='';badge.textContent='Preview';
    try{
      const draft=calculate();
      const {width,height}=draft;
      badge.textContent=draft.name;size.textContent=height.toLocaleString('en-US')+' rows × '+width+' columns';
      formula.textContent=draft.formula;
      const shown=Math.min(5,width);
      sample.style.gridTemplateColumns='repeat('+shown+',minmax(0,1fr))';
      const indexes=(length,n,keepLast)=>length<=n?seq(length):keepLast?[...seq(n-1),length-1]:seq(n);
      for(const y of indexes(height,draft.headers+4,totals.value==='1')){
        for(const x of indexes(width,shown,totals.value==='1')){
          const cell=draft.cells.get(y*maxCols+x);
          const total=totals.value==='1'?(y===height-1||+cols.value>=0&&x===width-1):
            totals.value==='-1'&&(y===draft.headers||+cols.value>=0&&x===1);
          const label=cell?.type===1&&y>=draft.headers&&x>0?
            (+cell.text).toLocaleString('en-US',{style:op.value==='PERCENTOF'?'percent':'decimal',maximumFractionDigits:2}):cell?.text||'';
          const field=element('span',y<draft.headers?'head':total?'total':'',label);
          field.title=label;if(x&&cell?.type===1)field.classList.add('amount');
          sample.append(field);
        }
      }
      p.ok.disabled=false;
    }catch(error){p.message.textContent=error.message}
  }
  filter.onchange=()=>{
    filterValues.length=0;match.replaceChildren();
    if(+filter.value>=0){
      const x=l+(+filter.value),seen=new Set();
      for(let y=start;y<=d;y++){
        const cell=model.getCell(book.index,y+1,x+1);
        if(!cell||cell.type===16)continue;
        const key=cell.type===2?excelString(cell.text):cell.text;
        if(seen.has(key))continue;
        seen.add(key);match.add(new Option(cell.formatted,filterValues.length));filterValues.push(key);
      }
    }
    preview();
  };
  for(const input of [rows,cols,values,op,totals,sort,relative,match])input.onchange=preview;
  p.content.append(group(element('strong','summary-source',sourceName),element('div','grow'),
    element('small','',(d-start+1).toLocaleString('en-US')+' records')),
    group(labelled('Rows',[rows]),labelled('Columns',[cols])),
    group(labelled('Values',[values]),labelled('Summarize by',[op])),
    group(labelled('Order',[sort]),labelled('Totals',[totals])),basis,
    group(labelled('Filter',[filter]),labelled('Equals',[match])),
    group(badge,element('div','grow'),size),sample,formula,
    element('small','',table?'A new sheet will update as the table changes, including new rows.':'A new sheet will recalculate when the selected cells change.'));
  preview();p.open(rows);
}
