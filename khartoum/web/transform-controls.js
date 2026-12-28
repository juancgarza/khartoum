"use strict";
const transformTypes=[['number','Decimal number'],['integer','Whole number'],['currency','Fixed decimal · 4 places'],['date','Date'],['datetime','Date and time'],['time','Time'],['logical','True / False'],['text','Text'],['any','Any type']];
const transformTextModes=[['trim','Trim whitespace'],['clean','Clean control characters'],['upper','UPPERCASE'],['lower','lowercase'],
  ['proper','Capitalize Each Word'],['length','Length'],['prefix','Add prefix'],['suffix','Add suffix'],['before','Before delimiter'],['after','After delimiter']];
function transformValueInput(label,initial,columns){
  const opts=[['s','Text'],['n','Number'],['d','Date'],['t','Time'],['b','True / False'],['','Null']];
  if(columns)opts.push(['c','Column']);
  const type=selectInput(label+' type',opts,initial[0]||'');
  const text=textInput(label,initial.length>1?transformText(initial):''),logical=selectInput(label,[['b1','True'],['b0','False']],initial==='b0'?initial:'b1');
  const column=selectInput(label,columns||[],initial[0]==='c'?initial.slice(1):null);
  const row=group(type,text);row.classList.add('query-value');
  const update=()=>row.replaceChildren(type,...(type.value?[type.value==='c'?column:type.value==='b'?logical:text]:[]));
  type.onchange=update;update();
  function value(){
    switch(type.value){
      case 'c':if(!column.value)throw Error('Choose a result column.');return 'c'+column.value;
      case 'n':if(!numeric(text.value.trim()))throw Error('Enter a number for '+label+'.');return 'n'+Number(text.value.trim());
      case 'b':return logical.value;
      case 't':{
        const time=/^(\d\d?):([0-5]\d)(?::([0-5]\d))?$/.exec(text.value.trim());
        if(!time||+time[1]>23)throw Error('Enter a clock time like 18:30.');
        return 't'+(+time[1]*3600+ +time[2]*60+Number(time[3]||0))/86400;
      }
      case 'd':{
        const n=excelDate(text.value.trim(),false);
        if(!Number.isFinite(n)||n<0||n>=2958466)throw Error('Use a valid date like 2026-07-14.');
        return 'd'+n;
      }
      case 's':return 's'+text.value;
      default:return '';
    }
  }
  return {field:labelled(label,[row]),value,type};
}
function transformFieldList(columns,selected,{title='Columns',order,detail,empty=false}={}){
  const root=element('div','query-fields'),list=element('div','query-column-list');
  const items=new Map();
  const previous=selected.filter(v=>columns.includes(v));
  const sorted=order?[...previous,...columns.filter(v=>!previous.includes(v))]:columns;
  function all(on){for(const item of items.values()){item.on.checked=on;item.update()}}
  const pick=group(element('span','caption',title),element('div','grow'),action('All',()=>all(true)),action('None',()=>all(false)));
  root.append(pick,list);
  for(const name of sorted){
    const box=checkBox(name,previous.includes(name));
    box.row.title=name;
    const row=group(box.row);row.classList.add('query-field');
    const extra=detail?.(name);
    if(extra)row.append(extra);
    if(order){
      const shift=(by)=>{
        const target=by<0?row.previousElementSibling:row.nextElementSibling;
        if(!target)return;
        if(by<0)target.before(row);else target.after(row);
        row.scrollIntoView({block:'nearest'});
      };
      row.append(action('',()=>shift(-1),'','ArrowUp'),action('',()=>shift(1),'','ArrowDown'));
      for(const [n,el] of [...row.querySelectorAll('button')].entries())el.setAttribute('aria-label','Move '+name+(n?' down':' up'));
    }
    function update(){if(extra)extra.disabled=!box.el.checked}
    box.el.onchange=update;update();
    items.set(row,{on:box.el,name,update,extra});list.append(row);
  }
  function selectedItems(){return [...list.children].map(row=>items.get(row)).filter(item=>item.on.checked)}
  function fields(){
    const names=selectedItems().map(item=>item.name);
    if(!names.length&&!empty)throw Error('Choose at least one column.');
    return names;
  }
  return {root,fields,extra:()=>selectedItems().map(item=>item.extra.value)};
}
function transformMeasures(columns,initial,selected){
  const root=element('div','query-options'),rows=new Set();
  const more=action('Add measure',()=>addMeasure(),'outline','Plus');
  function addMeasure(label,op='rows',field){
    const aggregate=selectInput('Aggregate',transformAggregates,op),column=selectInput('Measure column',columns,
      field||columns.find(c=>!selected.includes(c))||columns[0]);
    const output=textInput('Measure name',label||'Rows'+(rows.size?' '+(rows.size+1):''));
    const remove=action('',()=>{row.remove();rows.delete(get);more.disabled=false},'','Trash2');
    remove.setAttribute('aria-label','Remove measure');
    const row=group(output,aggregate,column,remove);row.classList.add('query-measure');
    const get=()=>({op:aggregate.value,field:aggregate.value==='rows'?'':column.value,label:output.value.trim()});
    function sync(rename){
      column.disabled=aggregate.value==='rows';
      if(rename)output.value=column.disabled?'Rows':aggregate.selectedOptions[0].text+' of '+column.value;
    }
    aggregate.onchange=column.onchange=()=>sync(true);sync(false);
    rows.add(get);more.disabled=rows.size>=32;
    root.insertBefore(row,more);
  }
  root.append(element('span','caption','New column · Calculation · Input column'),more);
  if(initial.labels?.length)initial.labels.forEach((name,i)=>addMeasure(name,initial.args?.[i*2],initial.args?.[i*2+1]));
  else addMeasure();
  return {root,read:()=>{
    const results=[...rows].map(run=>run());
    if(!rows.size||results.some(r=>!r.label))throw Error('Give each measure an output name.');
    return {labels:results.map(r=>r.label),args:results.flatMap(r=>[r.op,r.field])};
  }};
}
function transformStepPanel({op,frame,chosen,previous,other,second},apply){
  const columns=frame.columns,prev=previous||{},args=prev.args||[],labels=prev.labels||[];
  const selected=prev.fields||chosen,first=selected[0]||columns[0];
  const steps=[];
  const ui=panel(transformActions[op],previous?'Update step':'Add step',()=>{
    const result={op};
    for(const read of steps)Object.assign(result,read());
    if(result.labels?.some(name=>!name.trim()))throw Error('Enter each new column name.');
    return apply(result);
  });
  const body=ui.content;
  ui.dialog.classList.add('query-settings');
  const hint=text=>body.append(element('p','',text));
  function one(label='Column',name=first){
    const input=selectInput(label,columns,columns.includes(name)?name:columns[0]);
    body.append(labelled(label,[input]));return input;
  }
  function mode(label,opts){
    const value=selectInput(label,opts,prev.mode||opts[0][0]);
    body.append(labelled(label,[value]));steps.push(()=>({mode:value.value}));return value;
  }
  function multiple(opts={},defaultNames){
    const picker=transformFieldList(columns,prev.fields||(selected.length?selected:defaultNames||[first]),opts);
    body.append(picker.root);steps.push(()=>({fields:picker.fields()}));
    return picker;
  }
  function output(def){
    const name=textInput('New column',labels[0]??def);
    body.append(labelled('New column',[name]));steps.push(()=>({labels:[name.value.trim()]}));
  }
  if(['keep','drop','reorder','combine'].includes(op)){
    multiple({order:op!=='drop'},op==='drop'?[first]:columns);
    if(op==='reorder')hint('Checked columns move to the front in the order shown.');
    if(op==='combine'){
      const sep=textInput('Separator',args[0]??' ');
      body.append(labelled('Separator',[sep]));output('Merged');
      steps.push(()=>({args:[sep.value]}));
    }
  }else if(['rename','sort','rank'].includes(op)){
    const sort=op!=='rename';
    const picker=multiple({order:sort,detail:name=>{
      const index=selected.indexOf(name);
      return sort?selectInput('Order for '+name,[['asc','Ascending'],['desc','Descending']],args[index]||(op==='sort'?prev.mode||'asc':'desc')):
        textInput('Rename '+name,labels[index]||name);
    }});
    steps.push(()=>sort?{args:picker.extra()}:{labels:picker.extra().map(v=>v.trim())});
    if(sort)hint('The first checked column is the primary sort key.');
    if(op==='rank'){
      mode('Tied values',[['competition','Competition · 1, 1, 3'],['dense','Dense · 1, 1, 2'],['ordinal','Ordinal · 1, 2, 3']]);
      output('Rank');
    }
  }else if(['distinct','removeEmpty','removeErrors'].includes(op)){
    multiple({},columns);
    if(op==='distinct')mode('Keep',[['first','First occurrence'],['last','Last occurrence']]);
    else hint(op==='removeEmpty'?'Remove rows where every checked column is blank.':'Remove rows with an error in any checked column.');
  }else if(['text','type','fill','replace','errors'].includes(op)){
    multiple();
    if(op==='type')mode('Data type',transformTypes);
    if(op==='fill')mode('Direction',[['down','Down'],['up','Up']]);
    if(op==='text'){
      const operation=mode('Operation',transformTextModes),extra=textInput('Text or delimiter',args[0]??'');
      const field=labelled('Text or delimiter',[extra]);
      const sync=()=>{field.hidden=!['prefix','suffix','before','after'].includes(operation.value)};
      operation.onchange=sync;sync();body.append(field);
      steps.push(()=>({args:field.hidden?[]:[extra.value]}));
    }
    if(op==='replace'||op==='errors'){
      const next=transformValueInput('Replace with',args.at(-1)??(op==='errors'?'':'s'));
      if(op==='replace'){
        const method=mode('Match',[['whole','Whole cell'],['part','Part of text']]);
        const find=transformValueInput('Find value',args[0]??'s');
        body.append(find.field);
        steps.push(()=>{
          if(method.value==='part'&&(find.type.value!=='s'||next.type.value!=='s'||find.value()==='s'))throw Error('Choose Text for both values and enter text to find.');
          return {args:[find.value(),next.value()]};
        });
      }else steps.push(()=>({args:[next.value()]}));
      body.append(next.field);
    }
  }else if(op==='filter'){
    const column=one(),test=mode('Condition',transformTests);
    const sample=frame.cells.find((raw,i)=>i%columns.length===columns.indexOf(column.value)&&raw&&!raw.startsWith('e'));
    const match=transformValueInput('Compare with',args[0]??(sample?.[0]==='b'?'b1':(sample?.[0]||'s')));
    const sync=()=>{match.field.hidden=['empty','present','error','valid'].includes(test.value)};
    body.append(match.field);test.onchange=sync;sync();
    steps.push(()=>({fields:[column.value],args:[match.field.hidden?'':match.value()]}));
  }else if(op==='if'||op==='cases'){
    output('Result');steps.push(transformConditions(body,frame,first,prev));
  }else if(op==='extract'){
    const column=one(),delimiter=textInput('Delimiter',args[0]??' ');
    const position=textInput('Item number',(prev.count??0)+1,'number');position.min='1';position.max='32768';
    const csv=checkBox('Respect CSV quotes',args[1]==='csv');
    body.append(labelled('Delimiter',[delimiter]));
    mode('Count from',[['first','Start of text'],['last','End of text']]);
    body.append(labelled('Item number',[position]),csv.row);output('Part');
    hint('The first item is 1. If the item is missing, the result is null.');
    steps.push(()=>{
      const n=position.valueAsNumber;
      if(!Number.isInteger(n)||n<1||n>32768||!delimiter.value)throw Error('Choose an item from 1 to 32,768 and enter a delimiter.');
      return {fields:[column.value],args:[delimiter.value,csv.el.checked?'csv':'raw'],count:n-1};
    });
  }else if(op==='slice'){
    mode('Rows',[['top','Keep top'],['bottom','Keep bottom'],['skip','Remove top'],['drop','Remove bottom']]);
    const count=textInput('Number of rows',prev.count??10,'number');count.min=0;count.required=true;
    body.append(labelled('Number of rows',[count]));steps.push(()=>({count:count.valueAsNumber}));
  }else if(op==='split'){
    const column=one(),delimiter=textInput('Delimiter',args[0]??',');
    body.append(labelled('Delimiter',[delimiter]));
    const split=mode('Split at',[['every','Each occurrence into columns'],['first','First occurrence'],['last','Last occurrence'],['rows','Each occurrence into rows']]);
    const quotes=checkBox('Respect CSV quotes',args[1]==='csv');
    const extras=selectInput('Extra values',[['error','Stop with an error'],['ignore','Ignore extra values']],args[2]||'error');
    const names=textInput('Output names',labels.join('\n'),'textarea');names.rows=3;
    const destination=labelled('Output names · Optional, one per line',[names]);
    const overflow=labelled('Extra values',[extras]);
    const tip=element('p','','Repeat the other columns for each piece. Empty cells keep one row.');
    body.append(quotes.row,destination,overflow,tip);
    function updateSplit(){
      const rows=split.value==='rows',each=split.value==='every';
      quotes.row.hidden=!rows&&!each;
      destination.hidden=rows;overflow.hidden=!each||!names.value.trim();tip.hidden=!rows;
    }
    split.onchange=names.oninput=updateSplit;updateSplit();
    steps.push(()=>{
      const labels=split.value!=='rows'&&names.value.trim()?names.value.trim().split(/\r?\n/).map(n=>n.trim()):[];
      const args=[delimiter.value];
      const csv=quotes.el.checked&&!quotes.row.hidden,ignore=extras.value==='ignore'&&!overflow.hidden;
      if(csv||ignore)args.push(csv?'csv':'raw');
      if(ignore)args.push('ignore');
      return {fields:[column.value],args,labels};
    });
  }else if(op==='duplicate'){
    const column=one();
    output(first.slice(0,249)+' copy');steps.push(()=>({fields:[column.value]}));
  }else if(op==='date'){
    steps.push(transformDateFields(body,one(),previous));
  }else if(op==='constant'){
    output('Value');
    const value=transformValueInput('Value',args[0]??'');
    body.append(value.field);
    hint('Fill every row with one value. Choose Null for an empty column.');
    steps.push(()=>({args:[value.value()]}));
  }else if(op==='index'){
    const start=textInput('Starting index',prev.count??1,'number'),increment=textInput('Increment',prev.delta??1,'number');
    start.required=increment.required=true;
    body.append(group(labelled('Starting index',[start]),labelled('Increment',[increment])));output('Index');
    steps.push(()=>({count:start.valueAsNumber,delta:increment.valueAsNumber}));
  }else if(op==='formula'){
    output('Custom');
    mode('Write result',[['add','Add a new column'],['date','Add date column'],['time','Add time column'],['update','Replace column with the same name']]);
    const formula=textInput('Column formula',args[0]??'='+rowHeading(first),'textarea');formula.rows=3;
    const insert=selectInput('Column to insert',columns,first);
    const put=action('Insert column',()=>{
      formula.setRangeText(rowHeading(insert.value),formula.selectionStart,formula.selectionEnd,'end');formula.focus();
    },'outline');
    body.append(labelled('Excel formula',[formula]),group(insert,put));
    hint('Use a formula such as =[@Units]*[@Price]. The current result is the table Data. Formulas can only read this temporary table.');
    const keep=checkBox('Return null for missing row inputs',!!prev.fields?.length);body.append(keep.row);
    steps.push(()=>{
      const fields=keep.el.checked?[...new Set([...structuredTokens(formula.value)].flatMap(({spec})=>{
        const [kind,col]=selectorTerms(spec);
        return kind?.section==='#THIS ROW'&&col?.column?[col.column]:[];
      }))]:[];
      return {fields,args:[formula.value.trim()]};
    });
  }else if(op==='group'){
    multiple({title:'Group by',empty:true});
    mode('Grouping',[['global','All matching rows'],['local','Consecutive matching rows']]);
    hint('Leave all columns unchecked for a single summary.');
    const measures=transformMeasures(columns,prev,selected);
    body.append(measures.root);steps.push(measures.read);
  }else if(op==='unpivot'){
    mode('Unpivot',[['selected','Selected columns'],['others','Other columns']]);multiple();
    const attr=textInput('Attribute column',labels[0]||'Attribute'),value=textInput('Value column',labels[1]||'Value');
    body.append(group(labelled('Attribute column',[attr]),labelled('Value column',[value])));
    steps.push(()=>({labels:[attr.value.trim(),value.value.trim()]}));
  }else if(op==='pivot'){
    const attr=one('Pivot column'),value=one('Values column',selected[1]||columns.find(c=>c!==first));
    mode('Aggregate values',[[ 'single','Do not aggregate' ],...transformAggregates]);
    const headings=textInput('Pivot headings',labels.join('\n'),'textarea');headings.rows=3;
    body.append(labelled('Ordered headings · Optional, one per line',[headings]));
    steps.push(()=>({fields:[attr.value,value.value],labels:headings.value.trim()?headings.value.trim().split(/\r?\n/):[]}));
  }else if(op==='parameter'){
    const left=one(),right=selectInput('Parameter column',second.columns,args[0]||second.columns[0]);
    mode('Condition',transformTests.filter(([id])=>['eq','ne','gt','ge','lt','le'].includes(id)));
    const row=textInput('Parameter row',(prev.count||0)+1,'number');
    row.min=1;row.max=50000;row.required=true;
    const value=element('small','');
    value.setAttribute('role','status');
    function show(){
      const i=row.valueAsNumber-1,width=second.columns.length;
      const raw=second.cells[i*width+second.columns.indexOf(right.value)];
      value.textContent=raw==null?'Row unavailable':raw===''?'Current value · null':'Current value · '+transformText(raw);
    }
    row.oninput=right.onchange=show;show();
    body.append(group(labelled('Parameter column',[right]),labelled('Parameter row',[row])),value);
    hint('Read the comparison value from '+transformLabel(other)+' on each refresh. The first data row is 1.');
    steps.push(()=>{
      const n=row.valueAsNumber;
      if(!Number.isInteger(n)||n<1||n>second.cells.length/second.columns.length)throw Error('Choose a data row inside the second source.');
      return {other,fields:[left.value],args:[right.value],count:n-1};
    });
  }else if(op==='cross'){
    const count=frame.cells.length/columns.length*(second.cells.length/second.columns.length);
    hint('Pair every row with every row of '+transformLabel(other)+' · '+count.toLocaleString()+' rows.');
    const prefix=textInput('Prefix',args[0]??'Right.');
    const expand=transformFieldList(second.columns,labels.length?labels:second.columns,{title:'Expand columns',order:true});
    body.append(expand.root,labelled('Prefix',[prefix]));
    steps.push(()=>({other,args:[prefix.value],labels:expand.fields()}));
  }else if(['join','joinFlat','joinSummary'].includes(op)){
    const right=second.columns;
    hint('Match keys with '+transformLabel(other)+'. Choose a corresponding column on the right for each selected key.');
    const join=mode('Join kind',op==='joinSummary'?transformJoins.slice(0,2):
      op==='joinFlat'?[transformJoins[1],transformJoins[0],...transformJoins.slice(2)]:transformJoins);
    const keys=multiple({title:'Matching columns',detail:name=>selectInput('Match '+name,right,
      (prev.fields?.includes(name)&&args[prev.fields.indexOf(name)+1])||(right.includes(name)?name:right[0]))});
    if(op==='joinSummary'){
      hint('Add summary columns without duplicating input rows. On a left join, missing matches have count 0 and other results are blank.');
      const measures=transformMeasures(right,{labels,args:args.slice((prev.fields?.length||0)+1)},[]);
      body.append(measures.root);
      steps.push(()=>{
        const data=measures.read();
        return {other,labels:data.labels,args:['',...keys.extra(),...data.args]};
      });
    }else if(op==='joinFlat'){
      hint('Inner joins keep matching key names once. For other duplicate column names, rename a column or use Merge queries with a prefix.');
      steps.push(()=>({other,args:['',...keys.extra()]}));
    }else{
      const prefix=textInput('Prefix',args[0]??'Right.');
      const expand=transformFieldList(right,labels.length?labels:right,{title:'Expand columns'});
      const extras=element('div','query-options');extras.append(expand.root,labelled('Prefix',[prefix]));body.append(extras);
      const update=()=>{extras.hidden=join.value.endsWith('Semi')||
        join.value.endsWith('Anti')&&!(prev.mode?.endsWith('Anti')&&labels.length)};
      join.onchange=update;update();
      steps.push(()=>({other,args:[prefix.value,...keys.extra()],labels:extras.hidden?[]:expand.fields()}));
    }
  }
  if(['filter','if','cases','group','sort','rank','join','joinFlat','joinSummary','parameter','distinct','replace','pivot'].includes(op)){
    const ignore=checkBox('Ignore case',prev.ignoreCase);body.append(ignore.row);
    steps.push(()=>({ignoreCase:ignore.el.checked}));
  }
  ui.open();
}
