"use strict";
const pivotFormats=[['','General'],['#,##0','Whole number'],['#,##0.00','Number'],['0.0%','Percentage'],
  ['0.00%','Percentage · 2 decimals'],['"$"#,##0.00','Currency']];
function pivotFieldEditor(source,defs,edit,apply){
  const prior=defs[edit];
  const name=textInput('Field name',prior?.name||''),expression=textInput('Field formula','='+(prior?.formula||''),'textarea');
  name.maxLength=255;expression.maxLength=8193;expression.spellcheck=false;
  const formats=pivotFormats.slice();
  if(prior?.format&&!formats.some(([value])=>value===prior.format))formats.push([prior.format,prior.format]);
  const format=selectInput('Number format',formats,prior?.format||'');
  const choices=source.headings.concat(defs.filter(d=>d!==prior).map(d=>d.name));
  const list=selectInput('Insert a field',choices);
  list.size=Math.min(7,Math.max(3,choices.length));
  const add=checkBox('Add to Values',true),result=element('div','pivot-result');
  const ui=panel(prior?'Edit calculated field':'Calculated field',prior?'Save':'Add',()=>{
    const {next}=plan();
    apply(next,!prior&&add.el.checked);
  });
  ui.dialog.classList.add('pivot-calculation');
  function plan(){
    const item={name:name.value.trim(),formula:expression.value.trim().replace(/^=/,'').trim()};
    if(!item.name)throw Error('Give this field a name.');
    if(!item.formula)throw Error('Insert a source field or enter a formula.');
    if(format.value)item.format=format.value;
    const next=defs.map(d=>d===prior?item:prior&&prior.name!==item.name?
      {...d,formula:renamePivotOperand(d.formula,prior.name,item.name)}:d);
    if(!prior)next.push(item);
    const plans=calculatedFields(source.headings,next);
    return {next,item,plans};
  }
  function preview(){
    if(!ui.dialog.open)return;
    result.replaceChildren();
    try{
      const {item,plans}=plan();
      const v=pivotValue(item.name,'SUM'),base={...source,calculated:plans};
      const formula=pivotFormula(base,{pages:[]},v,{items:[]},{items:[]},0,0,[]).slice(1);
      if(formula.length>8191)throw Error('Shorten this expression.');
      const [[cell]]=model.probe([{i:source.i,x:0,y:0,formula}]);
      const label=cell.type===1&&item.format?renderedValue(cell.text,+cell.text,{numFmt:item.format}):cell.text;
      result.append(element('small','','All source rows'),element('b',cell.type===16?'fault':'',label));
    }catch(e){result.append(element('small','',e.message))}
  }
  function insert(){
    if(!list.value)return;
    expression.focus();
    expression.setRangeText(pivotFieldName(list.value),expression.selectionStart,expression.selectionEnd,'end');
    changed();
  }
  let timer;
  function changed(){
    clearTimeout(timer);ui.message.textContent='';result.replaceChildren();
    if(!name.value.trim()||!expression.value.replace(/^=/,'').trim())return;
    if(source.range[3]-source.range[1]<20000)timer=setTimeout(preview,200);
  }
  list.ondblclick=insert;
  list.onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();insert()}};
  const input=element('div','pivot-expression');
  input.append(labelled('Formula',[expression]),element('small','','Use field names and arithmetic. Put multiword names in single quotes.'),
    group(action('Check formula',preview,'outline'),result));
  const palette=labelled('Available fields',[list,action('Insert field',insert,'outline')]);
  ui.content.append(group(labelled('Name',[name]),labelled('Number format',[format])),
    element('small','','Khartoum sums each field within the group before applying the formula. Grand totals use all matching rows.'),
    group(palette,input));
  if(!prior)ui.content.append(add.row);
  ui.content.oninput=changed;
  ui.dialog.addEventListener('close',()=>clearTimeout(timer));
  ui.open(prior?expression:name);
  if(prior)changed();
}

function pivotComparisonEditor(item,n,origin,measure){
  const base=selectInput('Base field'+n,[]),peer=selectInput('Base item'+n,[]);
  const baseBox=labelled('Base field',[base]),peerBox=labelled('Base item',[peer]);
  const caption=textInput('Value caption'+n,measure?.caption||'');
  caption.maxLength=255;caption.placeholder='Automatic';
  const more=element('details','pivot-caption');
  const options=[['','Automatic'],['General','General'],...pivotFormats.slice(1)];
  if(measure?.format&&!options.some(([k])=>k===measure.format))options.push([measure.format,measure.format]);
  const format=selectInput('Value number format'+n,options,measure?.format||'');
  more.append(element('summary','','Caption and number format'),caption,format);
  const fields=group(baseBox,peerBox);
  fields.classList.add('pivot-base');
  const controls=element('div','pivot-compare');
  controls.append(fields,more);
  let keys='',field='',items=[],start=measure?.baseField,wanted=measure?.baseItem;
  function refresh(dimensions){
    item.show.title=item.show.selectedOptions[0]?.textContent||'';
    fields.hidden=!pivotNeedsBase(item.show.value);
    if(fields.hidden)return;
    const {rowFields,colFields,groups}=dimensions();
    const options=[...rowFields,...colFields];
    const key=JSON.stringify([options,groups]);
    if(key!==keys){
      const current=start||base.value;
      base.replaceChildren(...options.map(v=>new Option(v,v)));
      if(options.includes(current))base.value=current;
      keys=key;field='';start=null;
    }
    peerBox.hidden=!pivotNeedsItem(item.show.value);
    if(peerBox.hidden||field===base.value)return;
    const source=groupSource(pivotSource({source:origin}),groups);
    items=pivotDimensions(source,[base.value],pivotSourceRows(source,[]),false,false).flatMap(o=>o.items);
    peer.replaceChildren(new Option('(previous)','previous'),new Option('(next)','next'),
      ...items.slice(0,10000).map((o,j)=>new Option(o.label,j)));
    if(wanted){
      const j=typeof wanted==='string'?wanted:items.findIndex(o=>pivotMemberKey(o)===pivotMemberKey(wanted));
      if(j!==-1)peer.value=String(j);
      wanted=null;
    }
    field=base.value;
  }
  function read(){
    const style=format.value?{format:format.value}:{};
    if(!pivotNeedsBase(item.show.value))return style;
    if(!base.value)throw Error('Choose a row or column to compare.');
    if(!pivotNeedsItem(item.show.value))return {...style,baseField:base.value};
    const baseItem=['previous','next'].includes(peer.value)?peer.value:items[+peer.value];
    if(!baseItem)throw Error('Choose a base item.');
    return {...style,baseField:base.value,baseItem};
  }
  return {refresh,read,caption,controls,format};
}
function pivotDisplayEditor(initial){
  const options=element('details','pivot-appearance');
  const replace=checkBox('Show a label for errors',initial?.errorCaption!=null);
  const errors=textInput('Error label',initial?.errorCaption||''),missing=textInput('Empty cell label',initial?.missingCaption||'');
  errors.placeholder='Leave empty for a blank';missing.placeholder='Blank';
  errors.maxLength=missing.maxLength=255;
  replace.el.onchange=()=>errors.disabled=!replace.el.checked;replace.el.onchange();
  options.append(element('summary','','Empty cells and errors'),labelled('Empty cells',[missing]),replace.row,errors);
  return {options,read:()=>({errorCaption:replace.el.checked?errors.value:undefined,missingCaption:missing.value})};
}

function pivotLayoutEditor(prior){
  const options=element('details','pivot-appearance pivot-layout');
  const report=selectInput('Report layout',reportForms,prior?.reportLayout||'tabular');
  const formBox=labelled('Report layout',[report]);
  const indent=textInput('Compact indent',String(prior?.indent??1),'number');
  Object.assign(indent,{min:0,max:127,step:1});
  const compact=labelled('Indent per level',[indent]);
  const rowName=textInput('Compact header',prior?.rowCaption||'Row Labels');
  const rowCaption=labelled('Row header',[rowName]);
  const grandName=textInput('Grand total caption',prior?.grandCaption||'Grand total');
  const grandLabel=labelled('Total caption',[grandName]);
  rowName.maxLength=grandName.maxLength=255;
  const gap=checkBox('Blank line after each outer item',!!prior?.blankRows);
  const repeat=checkBox('Repeat item labels',!prior||prior.repeatFields?.length===prior.rowFields.length-1);
  repeat.el.indeterminate=!repeat.el.checked&&!!prior?.repeatFields?.length;
  const summary=element('small','pivot-layout-note');
  const axis=selectInput('Show values in',[['columns','Columns'],['rows','Rows']],prior?.byRow?'rows':'columns');
  const order=selectInput('Place values',[]);
  const values=group(labelled('Show values in',[axis]),labelled('Place values',[order]));
  const grand=selectInput('Total position',[['both','Rows and columns'],['rows','Rows only'],['columns','Columns only']],
    prior?.rowTotals===false?'columns':prior?.columnTotals===false?'rows':'both');
  const subtotal=selectInput('Row subtotals',[['bottom','Below each group'],['top','Above each group']],prior?.subtotalTop?'top':'bottom');
  const totalBox=labelled('Grand totals for',[grand]),subBox=labelled('Row subtotals',[subtotal]);
  const sort=element('div','pivot-orders'),state=new Map((prior?.sorts||[]).map(s=>[s.field,{...s}]));
  const collapsed=structuredClone(prior?.collapsed||[]);
  const clear=action('Expand all items',()=>{collapsed.length=0;clear.hidden=true;options.dispatchEvent(new Event('input',{bubbles:true}))},'outline');
  clear.hidden=!collapsed.length;
  options.append(element('summary','','Layout and sorting'),group(formBox,compact),summary,
    group(rowCaption,grandLabel),repeat.row,gap.row,values,group(totalBox,subBox),sort,clear);
  report.onchange=()=>{if(report.value!=='tabular')subtotal.value='top'};
  let placement=prior?.measurePosition,key='';
  function refresh(dims,measures,totals,subtotals){
    const {rowFields:rows,colFields:cols}=dims;
    const labels=measures.map(m=>m.caption.value||m.input.selectedOptions[0]?.textContent?.replace(/^.*? · /,'')+' · '+m.op.value);
    const identity=JSON.stringify([axis.value,rows,cols,labels]);
    compact.hidden=rowCaption.hidden=report.value!=='compact'||!rows.length;
    indent.disabled=compact.hidden;grandLabel.hidden=!totals;
    formBox.hidden=!rows.length;
    summary.hidden=!rows.length;
    summary.textContent=report.value==='compact'?'Indent nested items under one row header.':
      report.value==='outline'?'Start each group on its own line, with a column per field.':
      'Use a column per field. Repeat labels to copy a complete list.';
    repeat.row.hidden=report.value!=='tabular'||rows.length<2;
    gap.row.hidden=rows.length<2;
    totalBox.hidden=!totals||!rows.length||!cols.length;
    subBox.hidden=!subtotals||rows.length<2;
    values.hidden=measures.length<2;
    if(identity===key)return;
    const fields=axis.value==='rows'?rows:cols;
    const selected=placement??(order.value===''?fields.length:+order.value);
    order.replaceChildren(new Option('After all fields',''),...fields.map((f,j)=>new Option('Before '+f,j)));
    order.value=selected>=fields.length?'':String(selected);
    order.disabled=!fields.length;
    placement=null;
    sort.replaceChildren();
    for(const name of [...rows,...cols]){
      const prior=state.get(name),direction=selectInput('Order of '+name,
        [['','Source order'],['ascending','Ascending'],['descending','Descending']],prior?.order||'');
      const by=selectInput('Sort '+name+' by',[['','Item labels'],...labels.map((title,j)=>[j,title])],prior?.measure??'');
      if(!by.selectedOptions.length)by.value='';
      by.disabled=!direction.value;
      direction.onchange=by.onchange=()=>{
        by.disabled=!direction.value;
        if(!direction.value)state.delete(name);
        else state.set(name,{field:name,order:direction.value,...(by.value===''?{}:{measure:+by.value})});
      };
      sort.append(group(labelled(name,[direction]),labelled('Sort by',[by])));
    }
    key=identity;
  }
  function remove(i){
    for(const item of state.values()){
      if(item.measure===i)delete item.measure;
      if(item.measure>i)item.measure--;
    }
    key='';
  }
  function read(dims,totals){
    const {rowFields:rows,colFields:cols}=dims,axes=[...rows,...cols],single=!rows.length||!cols.length;
    const outer=rows.slice(0,-1);
    const repeatFields=repeat.el.indeterminate?outer.filter(name=>prior?.repeatFields.includes(name)):repeat.el.checked?outer:[];
    return {byRow:axis.value==='rows',measurePosition:order.value===''?undefined:+order.value,
      reportLayout:report.value,repeatFields,blankRows:!!outer.length&&gap.el.checked,
      indent:compact.hidden?prior?.indent??1:+indent.value,rowCaption:rowName.value.trim(),grandCaption:grandName.value.trim(),
      rowTotals:totals&&(single||grand.value!=='columns'),columnTotals:totals&&(single||grand.value!=='rows'),
      subtotalTop:subtotal.value==='top',
      sorts:Array.from(state.values()).filter(s=>axes.includes(s.field)),
      collapsed:collapsed.filter(c=>rows.slice(0,-1).includes(c.field)||cols.slice(0,-1).includes(c.field))};
  }
  return {options,refresh,read,remove};
}
