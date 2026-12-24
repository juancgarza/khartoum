"use strict";
const validationKinds=[['list','Dropdown menu'],['range','Dropdown from range'],['checkbox','Checkbox'],['whole','Whole number'],['number','Decimal number'],['date','Date'],['length','Text length']];
const comparisons=[['between','Between'],['notBetween','Not between'],['equal','Equal to'],['notEqual','Not equal to'],['greaterThan','Greater than'],['lessThan','Less than'],['greaterThanOrEqual','Greater than or equal to'],['lessThanOrEqual','Less than or equal to']];
function validComparison(op,n,p,q){
  if(!Number.isFinite(n)||!Number.isFinite(p))return false;
  switch(op){
    case 'between':return n>=p&&n<=q;
    case 'notBetween':return n<p||n>q;
    case 'equal':return n===p;
    case 'notEqual':return n!==p;
    case 'greaterThan':return n>p;
    case 'lessThan':return n<p;
    case 'greaterThanOrEqual':return n>=p;
    case 'lessThanOrEqual':return n<=p;
    default:return false;
  }
}
function excelDate(text){
  if(numeric(text))return Number(text);
  const match=/^(\d{4})-(\d\d?)-(\d\d?)$/.exec(text),us=/^(\d\d?)\/(\d\d?)\/(\d{4})$/.exec(text);
  if(!match&&!us)return NaN;
  const y=match?+match[1]:+us[3],m=match?+match[2]:+us[1],d=match?+match[3]:+us[2];
  const value=new Date(Date.UTC(y,m-1,d));
  if(value.getUTCDate()!==d||value.getUTCMonth()!==m-1)return NaN;
  const epoch=value.getTime()/86400000+25569;
  return epoch<61?epoch-1:epoch;
}
function sourceArea(text,origin=book.index){
  let source=text.trim().replace(/^=/,'');
  const named=book.names?.find(n=>(n.scope==null||n.scope===origin)&&n.name.toLowerCase()===source.toLowerCase());
  if(named)source=named.formula.replace(/^=/,'');
  const bang=source.lastIndexOf('!');
  let i=origin;
  if(bang>=0){
    const name=source.slice(0,bang).replace(/^'|'$/g,'').replaceAll("''","'").toLowerCase();
    i=book.sheets.findIndex(s=>s.name.toLowerCase()===name);
    if(i<0)throw Error('Unknown source worksheet.');
    source=source.slice(bang+1);
  }
  return {i,range:rangeOf(source)};
}
function validationAt(x,y,s=current()){
  return s.validations?.findLast(rule=>inRect(x,y,rule.range));
}
function choicesFor(rule){
  if(!rule)return null;
  if(rule.kind==='list')return rule.options;
  if(rule.kind!=='range')return null;
  const {i,range}=sourceArea(rule.source),[l,t,r,d]=range;
  safeArea(...range,10000);
  const out=new Set();
  for(let y=t;y<=d;y++)for(let x=l;x<=r;x++){
    const v=model.getFormattedCellValue(i,y+1,x+1);
    if(v)out.add(v);
  }
  return [...out];
}
function validateValue(rule,v){
  if(v==='')return rule.allowBlank!==false;
  if(rule.kind==='checkbox')return /^(true|false)$/i.test(v);
  if(['list','range'].includes(rule.kind))return choicesFor(rule).includes(v);
  if(rule.kind==='whole'&&!Number.isInteger(Number(v)))return false;
  const value=rule.kind==='date'?excelDate(v):rule.kind==='length'?Array.from(v).length:Number(v);
  return validComparison(rule.op,value,+rule.first,+rule.second);
}
function clearOrValidate(x,y,v){
  const rule=validationAt(x,y),addr=ref(x,y);
  if(rule){
    if(!validateValue(rule,v))throw Error(rule.message||'Invalid value in '+addr+'. Check Data → Data validation.');
    return;
  }
  const options=styleAt(x,y).choices;
  if(options?.length&&v!==''&&!options.includes(String(v)))throw Error('Choose a value from the dropdown for '+addr);
}
function ruleName(rule){
  return validationKinds.find(([k])=>k===rule.kind)?.[1]||'Validation';
}
function setValidation(item,prior){
  const s=current();
  const conflicts=(s.validations||[]).filter(rule=>rule!==prior&&overlap(rule.range,item.range));
  if(conflicts.length)throw Error('Choose a range that does not overlap another validation rule.');
  change(()=>{
    const rules=s.validations??=[];
    if(prior)rules[rules.indexOf(prior)]=item;else rules.push(item);
    for(const [addr,st] of Object.entries(s.styles))if(st.choices&&inRect(...position(addr),item.range))delete st.choices;
  },true);
}
function validationPanel(prior=validationAt(a.x,a.y)){
  const range=textInput('Apply to range',selectionAddress(prior?.range||rect()));
  const kind=selectInput('Validation type',validationKinds,prior?.kind||'list');
  const source=textInput('List source',prior?.source||prior?.options?.join(', ')||styleAt(a.x,a.y).choices?.join(', ')||'');
  const op=selectInput('Comparison',comparisons,prior?.op||'between');
  const first=textInput('Minimum',prior?.first??''),second=textInput('Maximum',prior?.second??'');
  const fields=group(first,second),note=textInput('Custom error message',prior?.message||'');
  const blanks=checkBox('Allow blank cells',prior?.allowBlank!==false);
  const src=labelled('Dropdown options',[source]);
  const refresh=()=>{
    src.hidden=!['list','range'].includes(kind.value);
    src.firstChild.textContent=kind.value==='range'?'Source range or named range':'Comma-separated items';
    source.placeholder=kind.value==='range'?'Inventory!A2:A10':'Open, In progress, Done';
    op.hidden=fields.hidden=!src.hidden||kind.value==='checkbox';
    second.hidden=!['between','notBetween'].includes(op.value);
    first.placeholder=kind.value==='date'?'Start date or serial':second.hidden?'Value':'Minimum';
    second.placeholder=kind.value==='date'?'End date or serial':'Maximum';
  };
  kind.onchange=op.onchange=refresh;
  const p=panel('Data validation',prior?'Update rule':'Add rule',()=>{
    const item={range:rangeOf(range.value),kind:kind.value,message:note.value,allowBlank:blanks.el.checked};
    safeArea(...item.range);
    if(kind.value==='list'){
      item.options=[...new Set(source.value.split(',').map(x=>x.trim()).filter(Boolean))];
      if(item.options.length<1||item.options.length>500)throw Error('Enter 1 to 500 options.');
    }else if(kind.value==='range'){
      item.source=source.value;
      if(!choicesFor(item).length)throw Error('The source range contains no values.');
    }else if(kind.value!=='checkbox'){
      const parse=v=>kind.value==='date'?excelDate(v):v.trim()!==''?Number(v):NaN;
      item.first=parse(first.value);item.op=op.value;
      if(!Number.isFinite(item.first))throw Error('Enter a valid value.');
      if(!second.hidden){
        item.second=parse(second.value);
        if(!Number.isFinite(item.second)||item.first>item.second)throw Error('Check the minimum and maximum.');
      }
    }
    setValidation(item,prior);
  });
  p.content.append(labelled('Apply to range',[range]),labelled('Allow',[kind]),src,op,fields,blanks.row,note);
  const rules=current().validations;
  if(rules?.length){
    const list=element('div','rule-list');
    rules.forEach((rule,index)=>{
      const name=action(ruleName(rule)+' · '+selectionAddress(rule.range),()=>{p.dialog.close();validationPanel(rule)},'rule-name');
      const del=button('Remove validation','Trash2',()=>{
        change(()=>rules.splice(index,1),true);p.dialog.close();
      });
      del.type='button';list.append(group(name,del));
    });
    p.content.append(labelled('Existing rules',[list]));
  }
  refresh();p.open(kind);
}
function paintControl(td,span,x,y,st,v){
  const rule=validationAt(x,y);
  if(rule?.kind==='checkbox'){
    const check=element('input','cell-check');
    check.type='checkbox';check.checked=v==='TRUE'||v==='1';
    check.setAttribute('aria-label','Checkbox '+ref(x,y));
    check.onpointerdown=e=>e.stopPropagation();
    check.onchange=()=>attempt(()=>{
      select(x,y,false,false);writeCells(()=>set(x,y,check.checked?'TRUE':'FALSE'));focusGrid();
    });
    span.replaceChildren(check);return;
  }
  if(rule?['list','range'].includes(rule.kind):st.choices?.length){
    const pick=button('Choose value','ChevronDown',btn=>{
      const options=choicesFor(rule)||st.choices;
      if(!options.length)throw Error('The source range is empty.');
      openDropdown(btn,x,y,options);
    });
    pick.className='dropdown';pick.onpointerdown=e=>e.stopPropagation();td.append(pick);
  }
}
function activeFilters(s=current()){
  return s.filters||(s.filter?[s.filter]:[]);
}
function clearFilters(){
  change(()=>{delete current().filter;delete current().filters},true);
  revealCell(a.x,a.y);
}
function updateFilter(x,filter){
  const s=current();
  const filters=activeFilters().filter(rule=>rule.x!==x);
  if(filter)filters.push({x,...filter});
  change(()=>{
    delete s.filter;s.filters=filters;
    a={x,y:0};b={...a};
  },true);
  view.scrollTop=0;revealCell(x,0);
}
function filterPanel(x=a.x){
  const prior=activeFilters().find(rule=>rule.x===x);
  const mode=selectInput('Filter by',[['values','Choose values'],['contains','Text contains'],['not','Text does not contain'],['eq','Equals'],['gt','Greater than'],['lt','Less than'],['empty','Is empty'],['filled','Is not empty']],prior?.include?'values':prior?.op||(prior?'contains':'values'));
  const query=textInput('Search values'),criteria=textInput('Criteria',prior?.text||'');
  const options=new Map();
  for(const y of dataRows())if(y>0){const value=valueAt(x,y);options.set(value,(options.get(value)||0)+1)}
  if(!options.size)throw Error('Enter some values below the header first.');
  const sorted=Array.from(options.keys()).sort((u,v)=>u.localeCompare(v,undefined,{numeric:true}));
  const selected=new Set(prior?.include||sorted);
  const list=element('div','filter-list'),count=element('small');
  function matching(){
    const q=query.value.trim().toLowerCase();
    return sorted.filter(v=>v.toLowerCase().includes(q));
  }
  function tally(){count.textContent=selected.size+' of '+sorted.length+' selected'}
  function renderList(){
    const rows=matching();
    list.replaceChildren();
    for(const v of rows.slice(0,500)){
      const {el,row}=checkBox(v||'(Blanks)',selected.has(v));
      el.onchange=()=>{if(el.checked)selected.add(v);else selected.delete(v);tally()};
      row.append(element('div','grow'),element('small','',options.get(v)));list.append(row);
    }
    if(rows.length>500)list.append(element('small','','Showing 500 values. Search to narrow the list.'));
    if(!rows.length)list.append(element('small','','No matches'));
    tally();
  }
  function selectAll(value){
    for(const v of matching())if(value)selected.add(v);else selected.delete(v);
    renderList();
  }
  const choices=element('div','filter-choices');
  choices.append(query,group(action('Select all',()=>selectAll(true)),action('Clear',()=>selectAll(false)),element('div','grow'),count),list);
  const refresh=()=>{
    criteria.hidden=['values','empty','filled'].includes(mode.value);
    choices.hidden=mode.value!=='values';
  };
  query.oninput=renderList;mode.onchange=refresh;
  const p=panel('Filter '+(valueAt(x,0)||'column '+col(x)),'Apply',()=>{
    const op=mode.value,text=criteria.value;
    if(['gt','lt'].includes(op)&&!numeric(text))throw Error('Enter a number.');
    if(op==='values'&&selected.size===0)throw Error('Select one or more values.');
    updateFilter(x,op==='values'?selected.size===options.size?null:{include:Array.from(selected)}:{op,text});
  });
  p.content.append(mode,criteria,choices,element('small','','Row 1 stays visible. Other column filters remain active.'));
  if(prior)p.footer.prepend(action('Remove filter',()=>{updateFilter(x,null);p.dialog.close()}));
  renderList();refresh();p.open(mode);
}
// Row operations carry source text, layout and notes. Formulas move as relative
// references, with absolute anchors preserved by the same lexer used for fill.
function recordsIn(range){
  const [l,t,r,d]=range;
  safeArea(...range);
  if(gridState.filters)throw Error('Clear filters before rearranging data.');
  if(current().merges?.some(m=>overlap(m,range))||usedBounds().spills.some(m=>overlap(m,range)))throw Error('Select a range without merged cells or array outputs.');
  return seq(d-t+1).map(j=>{
    const y=t+j;
    return {y,cells:seq(r-l+1).map(i=>{
      const x=l+i,id=ref(x,y),text=valueAt(x,y);
      return {x,v:raw(x,y),text,n:numberAt(x,y,text),style:styleAt(x,y),note:current().notes?.[id],link:current().links?.[id]};
    })};
  });
}
function rearrange(records,range){
  const [l,t,r,d]=range;
  change(()=>{
    for(let y=t;y<=d;y++){
      const row=records[y-t];
      for(let x=l;x<=r;x++){
        const c=row?.cells[x-l];
        set(x,y,c?translated(c.v,0,y-row.y):'');
        duplicateStyle(x,y,c?.style);setNote(x,y,c?.note);
        if(current().links){
          if(c?.link)current().links[ref(x,y)]=c.link;else delete current().links[ref(x,y)];
        }
      }
    }
  });
}
function sortRecords(range,keys){
  const [l,t,r,d]=range;
  if(d<=t)throw Error('Select at least two data rows.');
  const records=recordsIn(range);
  const collator=new Intl.Collator('en',{numeric:true,sensitivity:'base'});
  records.sort((p,q)=>{
    for(const {x,order} of keys){
      const f=p.cells[x-l],s=q.cells[x-l];
      if(f.text===''||s.text===''){
        if(f.text!==s.text)return Number(f.text==='')-Number(s.text==='');
      }else{
        const diff=f.n!==null&&s.n!==null?f.n-s.n:collator.compare(f.text,s.text);
        if(diff!==0)return order*diff;
      }
    }
    return p.y-q.y;
  });
  rearrange(records,range);
}
function sortRange(direction){
  sortRecords(rect(),[{x:a.x,order:direction}]);
}
function analysisArea(){
  let [l,t,r,d]=rect();
  if(l===r&&t===d){
    const size=usedBounds();
    l=t=0;r=size.x;d=size.y;
  }
  safeArea(l,t,r,d);return [l,t,r,d];
}
function columnOptions([l,t,r],headers=true){
  return seq(r-l+1).map(i=>{
    const x=l+i,label=headers?valueAt(x,t):'';
    return [x,col(x)+(label?' · '+label.slice(0,48):'')];
  });
}
function sortPanel(){
  const area=analysisArea(),[l,t,r,d]=area;
  const headers=checkBox('Data has header row',true);
  const p=panel('Sort range '+selectionAddress(area),'Sort',()=>{
    if(!levels.length)throw Error('Choose a sort column.');
    sortRecords([l,t+Number(headers.el.checked),r,d],levels.map(({col,order})=>({x:+col.value,order:+order.value})));
  });
  const levels=[],list=element('div','levels');
  function addLevel(){
    if(levels.length>r-l||levels.length>=12)return;
    const col=selectInput('Sort column',columnOptions(area,headers.el.checked),l+levels.length),order=selectInput('Direction',[[1,'A → Z'],[-1,'Z → A']]);
    const level={col,order};
    const del=button('Remove sort column','X',()=>{levels.splice(levels.indexOf(level),1);row.remove()});del.type='button';
    const row=group(col,order,del);levels.push(level);list.append(row);
  }
  headers.el.onchange=()=>{
    for(const level of levels){
      const value=level.col.value;
      level.col.replaceChildren(...columnOptions(area,headers.el.checked).map(([x,title])=>new Option(title,x)));level.col.value=value;
    }
  };
  addLevel();p.content.append(headers.row,list,action('Add sort column',addLevel,'outline','Plus'));p.open(levels[0].col);
}
function removeDuplicates(){
  const area=analysisArea(),[l,t,r,d]=area;
  const headers=checkBox('Data has header row',true);
  const list=element('div','filter-list');
  const checks=columnOptions(area).map(([x,label])=>{const item=checkBox(label,true);list.append(item.row);return item.el});
  const p=panel('Remove duplicates','Remove',()=>{
    const range=[l,t+Number(headers.el.checked),r,d];
    if(!checks.some(input=>input.checked))throw Error('Select a column to compare.');
    const seen=new Set(),rows=recordsIn(range);
    const unique=rows.filter(row=>{
      const key=JSON.stringify(row.cells.filter((c,i)=>checks[i].checked).map(c=>c.text.toLowerCase()));
      if(seen.has(key))return false;
      seen.add(key);return true;
    });
    if(rows.length!==unique.length)rearrange(unique,range);
    notice((rows.length-unique.length)+' duplicate records removed. '+unique.length+' kept.');
  });
  p.content.append(element('p','','Compare '+selectionAddress(area)+' using these columns. Keep the first match, then move remaining cells up inside this range.'),headers.row,list);
  p.open();
}
function splitColumn(){
  const [l,t,r,d]=rect();
  if(l!==r)throw Error('Select cells in one column.');
  safeArea(l,t,r,d);
  if(gridState.filters)throw Error('Clear filters before splitting data.');
  const separator=selectInput('Separator',[[',','Comma'],[';','Semicolon'],[' ','Space'],['\t','Tab'],['|','Pipe'],['other','Custom']]);
  const other=textInput('Custom separator');other.hidden=true;
  const preview=element('div','format-preview'),overwrite=checkBox('Replace contents in adjacent cells');
  const split=v=>{
    const sep=separator.value==='other'?other.value:separator.value;
    if(!sep)return [v];
    if(sep===' ')return v.trim().split(/\s+/);
    if(sep.length===1&&!v.includes('\n'))return csvRows(v,sep)[0];
    return v.split(sep);
  };
  const refresh=()=>{
    other.hidden=separator.value!=='other';preview.textContent=split(valueAt(l,t)).join('  |  ');
  };
  separator.onchange=other.oninput=()=>attempt(refresh);refresh();
  const p=panel('Split text to columns','Split',()=>{
    if(!other.hidden&&!other.value)throw Error('Enter a separator.');
    const data=seq(d-t+1).map(j=>split(valueAt(l,t+j)));
    const width=data.reduce((n,row)=>Math.max(n,row.length),1);
    safeArea(l,t,l+width-1,d);
    if(width===1)throw Error('No separator found.');
    writeCells(()=>data.forEach((row,j)=>row.forEach((v,i)=>{
      if(i&&!overwrite.el.checked&&raw(l+i,t+j))throw Error('Adjacent cells contain data. Choose replace or make room.');
      set(l+i,t+j,/^[=+@]/.test(v)?"'"+v:v);
    })));
    selectRect([l,t,l+width-1,d]);
  });
  p.content.append(separator,other,labelled('First row',[preview]),overwrite.row,element('p','','Formulas in the source column will be replaced with displayed values.'));
  p.open(separator);
}
function dataMenu(el){
  const filters=activeFilters();
  popup(el,[
    ['Data studio…',()=>dataStudio(),'Database'],
    ['Import range to database…',()=>dataStudio('sql',{source:vaultOrigin?'server':'local',importRange:true}),'FileInput'],
    ['Object buckets…',()=>dataStudio('objects'),'Boxes'],
    ['Redis keys…',()=>dataStudio('redis'),'KeyRound'],
    ...(current().query?[
      ...(canFollow(current().query)?[[liveLink?'Pause live updates':'Start live updates…',toggleFollow,'Radio']]:[]),
      ['Refresh linked query',()=>refreshLinks(),'RefreshCw'],
      ['View source query…',()=>dataStudio('sql',{source:current().query.source,saved:{...current().query,name:current().name}}),'FileCode'],
      ['Unlink query',()=>change(()=>delete current().query,true),'Unlink']
    ]:[]),
    ...(book.sheets.some(s=>s.query)?[['Refresh all queries',()=>refreshLinks(true),'RotateCcw']]:[]),
    ['Sort range…',sortPanel,'ArrowDownWideNarrow'],
    ['Sort selection A → Z',()=>sortRange(1),'ArrowDown'],['Sort selection Z → A',()=>sortRange(-1),'ArrowUp'],
    ['Filter column '+col(a.x)+'…',()=>filterPanel(),'ListFilter'],
    ...(filters.length?[['Clear filters ('+filters.length+')',clearFilters,'X']]:[]),
    [current().pivot?'Edit pivot table…':'Pivot table…',()=>pivotPanel(),'TableProperties'],
    ...(current().pivot?[['Refresh pivot table',()=>makePivot(current().pivot,true),'RotateCcw']]:[]),
    ['Summarize by first column',pivot,'Sigma'],['Named ranges…',()=>namedRanges(el),'Tags'],
    ['Data validation…',()=>validationPanel(),'ListChecks'],['Add dropdown…',addDropdown,'ChevronDown'],
    ['Remove dropdown',()=>format({choices:null})],['Conditional formatting…',()=>conditionalPanel(),'Palette'],
    ['Remove duplicates…',removeDuplicates,'Copy'],['Split text to columns…',splitColumn,'TableColumnsSplit'],
    ['Find and replace…',()=>findCells(true),'Replace']
  ]);
}
const aggregates=[['SUM','Sum'],['COUNT','Count nonempty'],['AVERAGE','Average'],['MIN','Minimum'],['MAX','Maximum']];
function pivotPanel(){
  const prior=current().pivot;
  const i=prior?book.sheets.findIndex(s=>s.name===prior.sheet):book.index;
  if(i<0)throw Error('The source sheet is missing. Recreate this pivot from the source range.');
  const s=book.sheets[i],bounds=prior?.range||analysisArea(),[l,t,r,d]=bounds;
  if(l===r||t===d)throw Error('Select a header row and at least two columns of data.');
  const options=seq(r-l+1).map(k=>[l+k,col(l+k)+' · '+(model.getFormattedCellValue(i,t+1,l+k+1)||'Field '+(k+1))]);
  const row=selectInput('Row field',options,prior?.row??l),column=selectInput('Column field',[[-1,'None'],...options],prior?.column??-1);
  const measure=selectInput('Value field',options,prior?.measure??r);
  const aggregate=selectInput('Summarize by',aggregates,prior?.aggregate||'SUM');
  const totals=checkBox('Include grand totals',prior?.totals!==false),expand=checkBox('Include new rows at the bottom',prior?.expand??(d===usedBounds(s).y));
  const filter=selectInput('Filter field',[[-1,'No filter'],...options],prior?.filter??-1),match=textInput('Equals',prior?.match||'');
  const refresh=()=>match.disabled=filter.value==='-1';filter.onchange=refresh;refresh();
  const p=panel(prior?'Edit pivot table':'Create pivot table',prior?'Refresh':'Create',()=>{
    const spec={sheet:s.name,range:bounds,row:+row.value,column:+column.value,measure:+measure.value,aggregate:aggregate.value,totals:totals.el.checked,expand:expand.el.checked,filter:+filter.value,match:match.value};
    if(spec.row===spec.column)throw Error('Use different row and column fields.');
    if(spec.filter!==-1&&!spec.match)throw Error('Enter a value for the filter.');
    makePivot(spec,!!prior);
  });
  p.content.append(element('p','','Source · '+s.name+'!'+selectionAddress(bounds)),
    group(labelled('Rows',[row]),labelled('Columns',[column])),
    group(labelled('Values',[measure]),labelled('Summarize by',[aggregate])),
    group(labelled('Filter',[filter]),labelled('Equals',[match])),totals.row,expand.row,
    element('small','',prior?'Refresh replaces the generated cells. Undo will restore their previous contents.':'A new sheet will use live formulas. Refresh the pivot when groups change.'));
  p.open(row);
}
function literalCell(text){
  return /^[=@+'-]/.test(text)?"'"+text:text;
}
function excelString(text){
  return '"'+String(text).replaceAll('"','""')+'"';
}
function pivotCriterion(value){
  return excelString('='+value.replace(/[~*?]/g,'~$&'));
}
function makePivot(spec,refresh=false){
  const i=book.sheets.findIndex(s=>s.name===spec.sheet),source=book.sheets[i];
  if(!source)throw Error('Source sheet not found.');
  if(!aggregates.some(([k])=>k===spec.aggregate))throw Error('Unsupported aggregation.');
  const [l,t,r,last]=spec.range,d=spec.expand?Math.max(last,usedBounds(source).y):last;
  safeArea(l,t,r,d,1000000);
  const get=(x,y)=>model.getFormattedCellValue(i,y+1,x+1);
  const labels=new Map(),groups=new Map();
  const saveLabel=(map,x,y)=>{
    const label=get(x,y),key=label.toLowerCase();
    if(!map.has(key))map.set(key,{label,text:model.getCellType(i,y+1,x+1)===2});
  };
  for(let y=t+1;y<=d;y++){
    if(spec.filter!==-1&&get(spec.filter,y).toLowerCase()!==spec.match.toLowerCase())continue;
    if(!get(spec.row,y)&&!get(spec.measure,y)&&(spec.column<0||!get(spec.column,y)))continue;
    saveLabel(labels,spec.row,y);
    if(spec.column>=0)saveLabel(groups,spec.column,y);
  }
  if(!labels.size)throw Error('No source rows matched.');
  const n=(labels.size+1)*(groups.size+1);
  if(n>30000||n*(d-t)>30000000||groups.size>maxCols-2)throw Error('Choose fewer groups to limit the size of the pivot table.');
  const rows=Array.from(labels.values()),cols=Array.from(groups.values());
  const title=aggregates.find(([tag])=>tag===spec.aggregate)[1]+' of '+(get(spec.measure,t)||col(spec.measure));
  const header=group=>group.label?(group.text&&/^[=@+'$%0-9.-]|^(true|false)$/i.test(group.label)?"'"+group.label:literalCell(group.label)):'(blank)';
  const data=[[literalCell(get(spec.row,t)||'Group'),...(cols.length?cols.map(header):[title])]];
  if(cols.length&&spec.totals)data[0].push('Grand total');
  const range=x=>sheetPrefix(source.name)+absolute(x,t+1)+':'+absolute(x,d);
  const target=range(spec.measure);
  const formula=(row,group,y,x)=>{
    const criteria=[];
    const add=(field,entry,addr)=>{
      let test=addr;
      if(entry.text&&/[~?*]|^[<>=]/.test(entry.label))test=pivotCriterion(entry.label);
      if(!entry.label)test='""';
      criteria.push(range(field),test);
    };
    if(row)add(spec.row,row,'$A'+(y+1));
    if(group)add(spec.column,group,col(x)+'$1');
    if(spec.filter!==-1)criteria.push(range(spec.filter),pivotCriterion(spec.match));
    if(spec.aggregate==='COUNT')return '=COUNTIFS('+[target,'"<>"',...criteria].join(',')+')';
    const func=spec.aggregate+(criteria.length?'IFS':'');
    const expr=func+'('+[target,...criteria].join(',')+')';
    return spec.aggregate==='AVERAGE'?'=IFERROR('+expr+',0)':'='+expr;
  };
  const buildRow=row=>{
    const line=[row?header(row):'Grand total'];
    for(let x=1;x<data[0].length;x++)line.push(formula(row,cols[x-1],data.length,x));
    data.push(line);
  };
  rows.forEach(buildRow);if(spec.totals)buildRow(null);
  const height=data.length,width=data[0].length,styles={};
  for(let y=0;y<height;y++)for(let x=0;x<width;x++){
    const st={};
    if(!y)Object.assign(st,{bg:'#53212b',bold:true,color:'#ffffff'});
    else if(spec.totals&&(y===height-1||cols.length&&x===width-1))Object.assign(st,{bg:'#ffe6e8',bold:true});
    else if(!x)Object.assign(st,{bold:true,bg:'#f7f4ef'});
    if(x&&y&&spec.aggregate!=='COUNT'){
      const sample=source.styles[ref(spec.measure,t+1)];
      if(sample?.format||sample?.numFmt){
        st.format=sample.format;st.numFmt=sample.numFmt;st.decimals=sample.decimals;
      }
    }
    if(Object.keys(st).length)styles[ref(x,y)]=st;
  }
  const next={...spec,width,height};
  if(!refresh){
    const dest=sheet(uniqueName('Pivot'),data);
    Object.assign(dest,{styles,pivot:next,freezeRows:1,freezeCols:1});
    add(dest);
  }else{
    const dest=current(),prior=dest.pivot;
    change(()=>{
      for(let y=0;y<Math.max(height,prior.height);y++)for(let x=0;x<Math.max(width,prior.width);x++){
        const existing=x<prior.width&&y<prior.height,newCell=x<width&&y<height;
        if(!newCell&&!existing)continue;
        if(!existing&&raw(x,y))throw Error('Move existing data at '+ref(x,y)+' to make room for the pivot.');
        set(x,y,newCell?data[y][x]:'');
        duplicateStyle(x,y,styles[ref(x,y)]);
      }
      dest.pivot=next;
    });
  }
  notice((refresh?'Refreshed ':'Created ')+title+' · '+rows.length+' groups');
}
