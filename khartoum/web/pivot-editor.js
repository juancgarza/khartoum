"use strict";
// Preview and commit use one layout builder. Only the sampled cells are
// evaluated for the preview, in a separate model with a temporary tab.
function previewPivot(layout,sample){
  const {view,data,width,height,styles}=layout;
  const [l,t]=view.range,[left,top]=view.first;
  const test=previewModel(),tab=model.tabs.length;
  const indexes=(n,limit)=>n<=limit?seq(n):seq(limit-1).concat(n-1);
  const xs=indexes(width,Math.max(10,left-l+2)),ys=indexes(height,top-t+7);
  for(const y of ys)for(const x of xs){
    if(data[y][x])test.setUserInput(tab,t+y+1,l+x+1,data[y][x]);
  }
  test.evaluate();
  sample.style.gridTemplateColumns='repeat('+xs.length+',minmax(92px,1fr))';
  for(const y of ys)for(const x of xs){
    const cell=test.getCell(tab,t+y+1,l+x+1),style=styles[ref(l+x,t+y)]||{};
    const label=cell?.type===1?renderedValue((+cell.text).toLocaleString('en-US',{maximumFractionDigits:2}),+cell.text,style):cell?.text||'';
    const extra=style.bg==='#ffe6e8'?'total':y+t<top?'head':'';
    const span=element('span',extra,label);
    if(style.indent)span.style.paddingInlineStart=(8+Math.min(style.indent,6)*13)+'px';
    span.title=ref(l+x,t+y)+' · '+label;
    if(x+l>=left&&cell?.type===1)span.classList.add('amount');
    sample.append(span);
  }
}
function checkPivotTitle(title,prior){
  if(!title||title.length>255||/[\x00-\x1f]/.test(title))throw Error('Name the report using up to 255 characters.');
  if(title!==prior?.name&&model.pivots.flat().some(v=>v!==prior&&v.name.toUpperCase()===title.toUpperCase()))throw Error('That PivotTable name is already used.');
}
function nextPivotName(){
  const used=new Set(book.sheets.flatMap(s=>sheetPivots(s).map(v=>v.name.toUpperCase())));
  for(let i=1;;i++)if(!used.has('PIVOTTABLE'+i))return 'PivotTable'+i;
}
function pivotPanel(prior=selectedPivot()){
  if(prior?.filterOnly)return pivotFilterPanel(prior);
  const table=prior?null:tableAt();
  const origin=prior?.source||{sheet:current().name,table:table?.name,range:table?.range||analysisArea()};
  const source=pivotSource({source:origin}),[l,t,r,d]=source.range;
  if(l===r&&t!==d&&!prior)return pivotFilterPanel(null,origin);
  if(l===r||t===d)throw Error('Choose at least two columns with headings and a row of data.');
  const options=source.headings.map((name,i)=>[i+l,col(l+i)+' · '+name]);
  const label=x=>source.headings[x-l],idx=field=>field?source.field(field):-1;
  const numericFields=options.map(([x])=>x).filter(x=>{
    for(let y=t+1;y<=Math.min(t+100,d);y++)if(source.cell(x,y)?.type===1)return true;
    return false;
  });
  const defaultValue=numericFields.at(-1)??r;
  const initial=prior?pivotOptions(prior):null;
  let calculated=initial?.calculated||[],fieldFilters=initial?.fieldFilters||[];
  const calcList=element('div','pivot-calc-list'),filterList=element('div','pivot-filter-list');
  const valueOptions=()=>options.concat(calculated.map((f,i)=>['fx'+i,'ƒ  '+f.name]));
  const custom=v=>String(v).startsWith('fx')?calculated[+v.slice(2)]:null;
  const valueIndex=field=>{
    const j=calculated.findIndex(f=>f.name.toUpperCase()===field.toUpperCase());
    return j===-1?idx(field):'fx'+j;
  };
  const display=pivotDisplayEditor(initial),arrange=pivotLayoutEditor(initial);
  const anyTotals=!initial||initial.totals||initial.rowTotals&&!!initial.colFields.length||initial.columnTotals&&!!initial.rowFields.length;
  const totals=checkBox('Grand totals',anyTotals),sub=checkBox('Subtotals',initial?.subtotals??true);
  const expand=checkBox('Include new rows',initial?.expand??(d===usedBounds(source.s).y));
  const name=textInput('PivotTable name',prior?.name||nextPivotName());
  const p=panel(prior?'Edit pivot table':'Create pivot table',prior?'Refresh':'Create',()=>{
    clearTimeout(timer);
    const layout=buildPivotLayout(settings(),prior);
    putPivot(layout,prior);
  });
  p.dialog.classList.add('pivot-editor');
  const left=element('div','pivot-config'),right=element('div','pivot-preview');
  const sample=element('div','summary-sample'),size=element('small'),sourceTag=element('small','pivot-source');
  sourceTag.textContent=(source.table?source.table.name+' · ':'')+source.s.name+'!'+selectionAddress(source.range);
  const rows=[],cols=[],measures=[],filters=[];
  const panelRow=(title,onAdd)=>{
    const slot=element('div','pivot-slot'),add=action('Add '+title,onAdd,'pivot-add','Plus');
    return {slot,add,wrap:labelled(title[0].toUpperCase()+title.slice(1),[slot,add])};
  };
  const rowBox=panelRow('row field',()=>dimension(false,unused()));
  const colBox=panelRow('column field',()=>dimension(true,unused()));
  const valueBox=panelRow('value',()=>{
    const next=numericFields.find(x=>!measures.some(m=>+m.input.value===x));
    const op=next==null?pivotCalcs.find(([k])=>!measures.some(m=>+m.input.value===defaultValue&&m.op.value===k))?.[0]:'SUM';
    metric(next??defaultValue,op||'SUM');
  });
  const pageBox=panelRow('filter',()=>filter(remaining()));
  const remove=(list,item,lane)=>{
    const b=button('Remove field','X',()=>{
      const at=list.indexOf(item);
      if(list===measures){
        if(fieldFilters.some(f=>f.measure===at)){p.message.textContent='Remove the filter on this value first.';return}
        arrange.remove(at);
        fieldFilters=fieldFilters.map(f=>f.measure>at?{...f,measure:f.measure-1}:f);
      }
      lane.remove();list.splice(at,1);schedule();
    });
    b.type='button';b.classList.add('pivot-remove');
    return b;
  };
  const remaining=()=>{
    const used=new Set([...rows,...cols,...filters].map(o=>+o.input.value));
    return options.find(([x])=>!used.has(x))?.[0]??-1;
  };
  const unused=()=>Math.max(l,remaining());
  function dimension(column,x,initialGroup){
    const list=column?cols:rows,box=column?colBox:rowBox;
    const title=(column?'Column':'Row')+' field'+(list.length?' '+(list.length+1):'');
    const input=selectInput(title,[[-1,'None'],...options],x);
    const unit=selectInput('Group '+title.toLowerCase(),groupingUnits,initialGroup?.unit||'');
    const step=textInput('Interval for '+title.toLowerCase(),String(initialGroup?.step||1),'number');
    step.min='0';step.step='any';
    const item={input,unit,step,initialGroup},lane=element('div','pivot-dimension');
    const row=group(input),interval=labelled('Interval',[step]);
    function show(){
      unit.hidden=!numericFields.includes(+input.value);
      if(unit.hidden)unit.value='';
      interval.hidden=!['range','days'].includes(unit.value);
    }
    input.onchange=()=>{unit.value='';item.initialGroup=undefined;show()};
    unit.onchange=show;
    show();lane.append(row,unit,interval);
    if(list.length)row.append(remove(list,item,lane));
    list.push(item);box.slot.append(lane);schedule();
  }
  function calculation(edit=-1){
    pivotFieldEditor(source,calculated,edit,(next,add)=>{
      if(add&&measures.length>=16)throw Error('Remove a value first or turn off Add to Values.');
      const j=edit<0?next.length-1:edit;
      if(edit>=0)for(const m of measures){
        if(m.input.value==='fx'+j&&m.caption.value===pivotValue(calculated[j].name,'SUM').caption)m.caption.value='';
      }
      calculated=next;
      updateCalculations();
      if(add)metric('fx'+j,'SUM');
    });
  }
  function updateCalculations(removed=-1){
    calcList.replaceChildren();
    for(const [i,f] of calculated.entries()){
      const title=action(f.name,()=>calculation(i),'pivot-calc-title');
      const expression=element('code','','='+f.formula);
      const del=button('Delete '+f.name,'X',()=>attempt(()=>{
        if(measures.some(item=>item.input.value==='fx'+i))
          throw Error('Remove '+f.name+' from Values before deleting it.');
        const next=calculated.filter(d=>d!==f);
        calculatedFields(source.headings,next);calculated=next;updateCalculations(i);
      }));
      del.type='button';
      calcList.append(group(title,expression,del));
    }
    for(const item of measures){
      let id=item.input.value;
      if(removed>=0&&id.startsWith('fx')&&+id.slice(2)>removed)id='fx'+(+id.slice(2)-1);
      item.input.replaceChildren(...valueOptions().map(([value,name])=>new Option(name,value)));
      item.input.value=id;
    }
    schedule();
  }
  function metric(x,op,show='normal',measure=null){
    const n=measures.length?' '+(measures.length+1):'';
    const item={input:selectInput('Value field'+n,valueOptions(),x),op:selectInput('Summarize by'+n,pivotCalcs,op),
      show:selectInput('Show as'+n,pivotAs,show)};
    Object.assign(item,pivotComparisonEditor(item,n,origin,measure));
    const lane=element('div','pivot-metric'),entry=element('div','pivot-measure');
    lane.append(item.input,item.op,item.show);
    item.remove=remove(measures,item,entry);lane.append(item.remove);
    const update=()=>{
      item.op.disabled=!!custom(item.input.value);
      if(item.op.disabled)item.op.value='SUM';
    };
    item.input.onchange=item.op.onchange=()=>{item.caption.value='';update()};
    update();
    entry.append(lane,item.controls);
    measures.push(item);valueBox.slot.append(entry);schedule();
  }
  function filter(x,saved){
    const n=filters.length?' '+(filters.length+1):'';
    const input=selectInput('Filter field'+n,[[-1,'No page filter'],...options],x);
    const value=textInput('Equals'+n,saved?.value||''),choices=element('datalist');
    value.placeholder=saved?.value===''?'(blank)':'(All)';
    value.oninput=()=>value.placeholder='(All)';
    choices.id='pivot-items-'+(filters.length+1);
    value.setAttribute('list',choices.id);
    input.onchange=()=>{
      value.disabled=input.value==='-1';choices.replaceChildren();
      if(value.disabled)return;
      const items=new Set();
      for(let y=t+1;y<=d&&items.size<500;y++){
        const v=source.cell(+input.value,y)?.text;
        if(v)items.add(v);
      }
      for(const v of items)choices.append(new Option(v,v));
    };
    input.onchange();
    const lane=group(input,value,choices),item={input,value,saved};
    if(n)lane.append(remove(filters,item,lane));
    filters.push(item);pageBox.slot.append(lane);schedule();
  }
  function editFilter(index=-1){
    try{
      pivotFilterEditor(source,settings(),index,next=>{fieldFilters=next;schedule()});
    }catch(e){p.message.textContent=e.message}
  }
  const chosen=list=>list.filter(({input})=>input.value!=='-1');
  function dimensions(){
    const groups=[];
    const fields=list=>chosen(list).map(({input,unit,step,initialGroup})=>{
      const field=label(+input.value);
      if(!unit.value)return field;
      const n=['range','days'].includes(unit.value)?+step.value:1;
      if(!(n>0)||unit.value==='days'&&!Number.isInteger(n))throw Error('Use a positive interval. Days use whole numbers.');
      if(initialGroup&&initialGroup.unit===unit.value&&initialGroup.step===n){
        groups.push(initialGroup);return initialGroup.name;
      }
      const name=groupingUnits.find(u=>u[0]===unit.value)[1]+' ('+field+')';
      if(options.some(([j])=>label(j).toUpperCase()===name.toUpperCase()))throw Error('There is already a source field called '+name+'.');
      groups.push({name,field,step:n,unit:unit.value});return name;
    });
    return {rowFields:fields(rows),colFields:fields(cols),groups};
  }
  function settings(){
    const title=name.value.trim();
    checkPivotTitle(title,prior);
    const pageFields=chosen(filters).map(({input})=>label(+input.value));
    const pages=chosen(filters).flatMap(({input,value,saved})=>{
      const field=label(+input.value);
      if(saved?.field===field&&saved.value===value.value&&(value.value||value.placeholder==='(blank)'))return [saved];
      return value.value?[{field,value:value.value}]:[];
    });
    const used=new Set();
    const values=measures.map(item=>{
      const field=custom(item.input.value)?.name||label(+item.input.value),op=item.op.value;
      const value=pivotValue(field,op,item.caption.value.trim());
      if(!item.caption.value.trim()&&used.has(value.caption.toUpperCase())){
        const prefix=value.caption;
        let n=2;
        do{value.caption=prefix+' '+n++}while(used.has(value.caption.toUpperCase()));
      }
      used.add(value.caption.toUpperCase());item.refresh(dimensions);
      return {...value,show:item.show.value,...item.read()};
    });
    const dims=dimensions();
    return {name:title,source:origin,...dims,...arrange.read(dims,totals.el.checked),...display.read(),values,pages,pageFields,calculated,fieldFilters,
      totals:totals.el.checked,subtotals:sub.el.checked,expand:!source.table&&expand.el.checked};
  }
  let timer,initializing=true;
  function preview(){
    if(!p.dialog.open)return;
    clearTimeout(timer);
    sample.replaceChildren();size.textContent='';p.message.textContent='';
    try{
      const layout=buildPivotLayout(settings(),prior);
      size.textContent=layout.groups.toLocaleString('en-US')+' rows → '+layout.height+' × '+layout.width;
      previewPivot(layout,sample);
    }catch(e){p.message.textContent=e.message}
  }
  function schedule(){
    if(initializing)return;
    sub.row.hidden=rows.length<2&&cols.length<2;
    for(const [i,item] of measures.entries()){
      item.remove.hidden=measures.length<2;
      for(const control of [item.input,item.op,item.show,...item.controls.querySelectorAll('[aria-label]')]){
        const label=control.getAttribute('aria-label').replace(/ \d+$/,'');
        control.setAttribute('aria-label',label+(i?' '+(i+1):''));
      }
      try{item.refresh(dimensions)}catch(e){p.message.textContent=e.message}
    }
    try{arrange.refresh(dimensions(),measures,totals.el.checked,sub.el.checked)}catch(e){p.message.textContent=e.message}
    filterList.replaceChildren();
    if(fieldFilters.length){
      const fields=measures.map(m=>({caption:m.caption.value||custom(m.input.value)?.name||label(+m.input.value)}));
      for(const [i,f] of fieldFilters.entries()){
        const del=button('Clear filter on '+f.field,'X',()=>{fieldFilters.splice(i,1);schedule()});
        del.type='button';
        filterList.append(group(action(pivotFilterLabel(f,fields),()=>editFilter(i),'pivot-filter-button'),del));
      }
    }
    rowBox.add.hidden=rows.length>=8||rows[0]?.input.value==='-1';
    colBox.add.hidden=cols.length>=8||cols[0]?.input.value==='-1';
    valueBox.add.hidden=measures.length>=16;
    pageBox.add.hidden=filters.length>=8||filters[0]?.input.value==='-1';
    clearTimeout(timer);
    if((r-l+1)*(d-t)<20000)timer=setTimeout(preview,180);
    else{sample.replaceChildren();size.textContent='Click Preview to calculate'}
  }
  for(const column of [false,true]){
    const fields=column?initial?.colFields:initial?.rowFields;
    if(!fields?.length)dimension(column,!column&&!initial?l:-1);
    else for(const name of fields){
      const grouping=initial.groups.find(g=>g.name===name);
      dimension(column,idx(grouping?.field||name),grouping);
    }
  }
  for(const v of initial?.values||[pivotValue(label(defaultValue),numericFields.length?'SUM':'COUNT')])metric(valueIndex(v.field),v.aggregate,v.show,initial?v:null);
  if(initial?.pageFields.length)for(const name of initial.pageFields)filter(idx(name),initial.pages.find(p=>p.field===name));
  else filter(-1);
  p.content.oninput=schedule;p.content.onchange=schedule;
  p.dialog.addEventListener('close',()=>clearTimeout(timer));
  const axes=element('div','pivot-axes');axes.append(rowBox.wrap,colBox.wrap);
  valueBox.wrap.append(calcList,group(valueBox.add,flexSpace(),action('Calculated field…',()=>calculation(),'pivot-add','Plus')));
  pageBox.wrap.append(filterList,group(pageBox.add,flexSpace(),action('Field filter…',()=>editFilter(),'pivot-add','ListFilter')));
  left.append(axes,valueBox.wrap,pageBox.wrap,group(totals.row,sub.row,...(source.table?[]:[expand.row])),arrange.options,display.options);
  initializing=false;updateCalculations();
  right.append(group(element('strong','','Layout preview'),element('div','grow'),action('Preview',preview,'outline')),
    size,sample,element('small','',prior?'Refresh replaces the pivot cells. Undo restores the prior layout.':
      'Double-click a result to see its source rows. Refresh to include new groups.'));
  p.content.append(group(labelled('Report name',[name]),sourceTag),group(left,right));
  p.open(rows[0].input);
}
