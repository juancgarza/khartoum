"use strict";
const validationKinds=[['list','Dropdown menu'],['range','Dropdown from range'],['checkbox','Checkbox'],['whole','Whole number'],['number','Decimal number'],['date','Date'],['time','Time'],['length','Text length'],['custom','Custom formula'],['any','Any value']];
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
function excelDate(text,date1904=book?.date1904){
  if(numeric(text))return Number(text);
  const match=/^(\d{4})-(\d\d?)-(\d\d?)$/.exec(text),us=/^(\d\d?)\/(\d\d?)\/(\d{4})$/.exec(text);
  if(!match&&!us)return NaN;
  const y=match?+match[1]:+us[3],m=match?+match[2]:+us[1],d=match?+match[3]:+us[2];
  if(!date1904&&y===1900&&m===2&&d===29)return 60;
  const value=new Date(Date.UTC(y,m-1,d));
  if(value.getUTCDate()!==d||value.getUTCMonth()!==m-1)return NaN;
  const epoch=value.getTime()/86400000+25569;
  return (epoch<61?epoch-1:epoch)-excelOffset(date1904);
}
function sourceArea(text,origin=book.index,parse=rangeOf){
  let {source,i}=namedSource(text.trim().replace(/^=/,''),origin);
  const [item]=structuredTokens(source);
  const target=item?.raw===source&&item.name&&!item.external?tableByName(item.name):tableByName(source);
  if(target){
    const range=item?tableReferenceRange(target.table,item.spec):tableBody(target.table);
    if(!range)throw Error('Unknown table section or column.');
    return {i:target.i,range};
  }
  const bang=source.lastIndexOf('!');
  if(bang>=0){
    const name=source.slice(0,bang).replace(/^'|'$/g,'').replaceAll("''","'").toLowerCase();
    i=book.sheets.findIndex(s=>s.name.toLowerCase()===name);
    if(i<0)throw Error('Unknown source worksheet.');
    source=source.slice(bang+1);
  }
  return {i,range:parse(source)};
}
function validationAt(x,y,s=current()){
  return s.validations?.findLast(rule=>inRect(x,y,rule.range));
}
function ruleName(rule){
  return validationKinds.find(([k])=>k===rule.kind)?.[1]||'Validation';
}
function movedValidation(item,range){
  const copy={...item,range};
  for(const key of ['source','predicate','firstFormula','secondFormula']){
    if(!item[key]||key==='source'&&!item.relative)continue;
    copy[key]=validationFormula(item,item[key],range[0],range[1]);
  }
  return copy;
}
function setValidation(item,prior,ranges=[item.range]){
  const s=current(),old=s.validations||[];
  if(!ranges.length||ranges.length>1024)throw Error('Enter one to 1,024 validation ranges.');
  const additions=[];
  for(const range of ranges){
    if(old.some(v=>v!==prior&&overlap(v.range,range))||additions.some(v=>overlap(v.range,range)))
      throw Error('Choose a range that does not overlap another validation rule.');
    additions.push(additions.length?movedValidation(item,range):{...item,range});
  }
  change(()=>{
    const rules=s.validations??=[];
    if(prior)rules.splice(rules.indexOf(prior),1,...additions);else rules.push(...additions);
    validationMarkers.delete(s);
    for(const [addr,st] of Object.entries(s.styles))if(st.choices){
      const [x,y]=position(addr);
      if(ranges.some(range=>inRect(x,y,range)))delete st.choices;
    }
  },true);
}
function paintControl(td,span,x,y,st,v){
  const rule=validationAt(x,y);
  const state=cellCheckState(x,y,st);
  if(state)return paintCheckbox(td,span,x,y,state.on,state.formula);
  if(rule?.kind==='checkbox')return paintCheckbox(td,span,x,y,v==='TRUE'||v==='1',false);
  if(rule?rule.hideDropdown!==true&&['list','range'].includes(rule.kind):st.choices?.length){
    const pick=button('Choose value','ChevronDown',btn=>{
      const options=choicesFor(rule,x,y)||st.choices;
      if(!options.length)throw Error('The source range is empty.');
      openDropdown(btn,x,y,options);
    });
    pick.className='dropdown';pick.onpointerdown=e=>e.stopPropagation();td.append(pick);
  }
}
function sheetFilters(s){
  return s.filters||(s.filter?[s.filter]:[]);
}
function columnFilters(s){
  const rules=sheetFilters(s);
  return s.tables?.length?rules.concat(...s.tables.map(t=>t.filters||[])):rules;
}
function activeFilters(s=current()){
  const rules=columnFilters(s);
  return s.advanced?.hidden?[...rules,s.advanced]:rules;
}
function hiddenGridRows(s,i){
  const mask=model.filteredRows[i];
  const hidden=hiddenAxis(s,'y');
  return mask?.size?[...(hidden||[]),...mask]:hidden;
}
function clearFilters(){
  change(()=>{
    delete current().filter;delete current().filters;delete current().savedFilterRows;
    if(current().advanced)delete current().advanced.hidden;
    for(const table of current().tables||[])delete table.filters;
  });
  revealCell(a.x,a.y);
}
function updateFilter(x,filter,table=tableAt(x,a.y)){
  requireAction(current(),'autoFilter');
  if(sheetProtected(current())&&!table&&!current().autoFilter)throw Error('Set up the AutoFilter before protecting the sheet.');
  const group=table||current(),top=table?.range[1]??current().autoFilter?.[1]??0;
  const filters=sheetFilters(group).filter(rule=>rule.x!==x);
  if(filter)filters.push({x,...filter});
  change(()=>{
    delete current().savedFilterRows;delete group.filter;group.filters=filters;
    a={x,y:top};b={...a};
  });
  if(top===0)view.scrollTop=0;
  revealCell(x,top);
}
// Row operations carry source text, layout and notes. Formulas move as relative
// references, with absolute anchors preserved by the same lexer used for fill.
function recordsIn(range,tableSort=false){
  const [l,t,r,d]=range;
  safeArea(...range);
  if(activeFilters().length&&!tableSort)throw Error('Clear filters before rearranging data.');
  if(current().tables?.some(t=>overlap(t.range,range)&&(range[0]>t.range[0]||range[2]<t.range[2]||range[1]<tableBody(t)[1]||range[3]>tableBody(t)[3])))
    throw Error('Sort the whole table from a column heading to keep records together.');
  if(current().merges?.some(m=>overlap(m,range))||usedBounds().spills.some(m=>overlap(m,range)))throw Error('Select a range without merged cells or array outputs.');
  return seq(d-t+1).map(j=>{
    const y=t+j;
    return {y,cells:seq(r-l+1).map(i=>{
      const x=l+i,id=ref(x,y),text=valueAt(x,y);
      return {x,v:raw(x,y),text,n:numberAt(x,y,text),style:styleAt(x,y),note:current().notes?.[id],noteDetails:current().noteDetails?.[id],thread:current().threads?.[id],link:current().links?.[id],reading:current().readings?.[id],runs:current().runs?.[id],picture:current().pictures?.[id]};
    })};
  });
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
  requireRectangle();
  const [l,t,r,d]=rect();
  if(l!==r)throw Error('Select cells in one column.');
  safeArea(l,t,r,d);
  if(activeFilters().length)throw Error('Clear filters before splitting data.');
  textImportPanel({mode:'split',range:[l,t,r,d],lines:seq(d-t+1).map(j=>valueAt(l,t+j))});
}
const formulaRegions=[
  ['en-US','United States · $'],['en-GB','United Kingdom · £'],['es-MX','México · $'],
  ['es-ES','España · €'],['de-DE','Deutschland · €'],['fr-FR','France · €'],
  ['it-IT','Italia · €'],['pt-BR','Brasil · R$'],['ko-KR','South Korea · ₩'],
  ['ja-JP','Japan · ¥'],['zh-CN','China · ¥'],['zh-TW','Taiwan · NT$']
];
const calendarChoices=[['en','English'],['es','Español'],['fr','Français'],['de','Deutsch'],['it','Italiano'],['pt','Português'],['ko','Korean'],['ja','Japanese'],['zh','Chinese']];
function dateOrderPanel(review=false,suggestion){
  const order=selectInput('Text date order',[['MDY','Month first · 03/08 means March 8'],['DMY','Day first · 03/08 means 3 August']],suggestion?.dateOrder||book.dateOrder||'MDY');
  const language=selectInput('Calendar language',calendarChoices,suggestion?.calendar||book.calendarLanguage||'en');
  const region=selectInput('Formula region',formulaRegions,book.region||'en-US');
  const system=selectInput('Date system',[['1900','1900 · January 1, 1900 is day 1'],['1904','1904 · January 1, 1904 is day 0']],book.date1904?'1904':'1900');
  const systemHint=element('small');
  const explain=()=>{
    const changed=(system.value==='1904')!==!!book.date1904;
    systemHint.textContent=changed?'Existing numbers stay in place. Dates stored as numbers will move '+(book.date1904?'back':'forward')+' 1,462 days. Formulas and text dates recalculate.':
      'This workbook keeps its date system when exported to Excel.';
    systemHint.style.color=changed?'var(--accent)':'';
  };
  system.onchange=explain;explain();
  let applied=false;
  const p=panel('Date & region','Recalculate',()=>{
    const mac=system.value==='1904';
    if(mac!==!!book.date1904||order.value!==(book.dateOrder||'MDY')||language.value!==(book.calendarLanguage||'en')||region.value!==(book.region||'en-US')){
      change(()=>{book.dateOrder=order.value;book.calendarLanguage=language.value;book.region=region.value;
        if(mac)book.date1904=true;else delete book.date1904;
      });
    }
    applied=true;
  });
  if(suggestion)p.content.append(element('small','','Suggested settings are selected below. Recalculate changes the entire workbook, including hidden cells.'));
  p.content.append(labelled('Workbook date system',[system]),systemHint,
    labelled('Interpret text dates in this workbook',[order]),
    element('small','','This affects text inputs and formulas that read dates. Numeric dates and ISO dates keep their values.'),
    labelled('Month and weekday names in TEXT formulas',[language]),
    labelled('Currency, FIXED separators and summary labels',[region]),
    element('small','','The four East Asian regions enable ASC and DBCS width conversion and double-byte positions in LENB, MIDB and related functions.'),
    element('small','','Save as a Khartoum workbook to keep language and region choices. Excel uses its own regional settings.'));
  if(importBaselines.has(importChecks.get(book))){
    addExcelSettingsPreview(p,{order,system,language,region});
    if(review===true)p.dialog.addEventListener('close',()=>{if(applied)compatibilityDialog('recheck')},{once:true});
  }
  p.open(order);
}
function dataMenu(el){
  const filters=activeFilters();
  popup(el,[
    ['Get & Transform…',()=>transformEditor(),'TableColumnsSplit'],
    ['From Excel workbook…',()=>transformEditor({from:'workbook'}),'FileSpreadsheet'],
    ['Combine files…',()=>transformEditor({from:'combine'}),'FolderOpen'],
    ['Import text or CSV…',()=>textImportPanel(),'FileInput'],
    ['Text file sources…',textFilePanel,'FileCode'],
    ['Queries & Connections…',transformManager,'Layers3'],
    ...(agentLinkedResults().length?[['Preview refresh…',()=>agentWorkbench('refresh'),'RefreshCw']]:[]),
    ['Data studio…',()=>dataStudio(),'Database'],
    ['Import range to database…',()=>dataStudio('sql',{source:vaultOrigin?'server':'local',importRange:true}),'FileInput'],
    ['Object buckets…',()=>dataStudio('objects'),'Boxes'],
    ['Redis keys…',()=>dataStudio('redis'),'KeyRound'],
    ...(topicSource()&&topicSource()!==current()&&(!liveLink||!canFollow(current().query))?
      [[liveLink?'Pause live updates':'Follow RTD source…',()=>followQuery(topicSource()),'Radio']]:[]),
    ...(current().query?[
      ...(canFollow(current().query)?[[liveLink?'Pause live updates':'Start live updates…',toggleFollow,'Radio']]:[]),
      ['Refresh linked query',()=>refreshLinks(false,[current()]),'RefreshCw'],
      current().query.source==='transform'?['Edit transformation…',()=>transformEditor({sheet:current()}),'TableColumnsSplit']:
      ['View source query…',()=>dataStudio('sql',{source:current().query.source,saved:{...current().query,name:current().name}}),'FileCode'],
      ['Unlink query',()=>change(()=>delete current().query,true),'Unlink']
    ]:[]),
    ...(tableAt()?.queryName?queryTableActions(tableAt()):[]),
    ...(queryTargetList(book.sheets).length||refreshReports().length?[['Refresh All',refreshAllData,'RotateCcw']]:[]),
    ...tableMenuItems(),
    ['Data form…',dataForm,'ClipboardList'],
    ['Analyze data…',analyzeDataPanel,'ChartNoAxesCombined'],
    ['Column profile…',()=>columnProfilePanel(),'ChartColumn'],
    ['Quick Analysis…',quickAnalysis,'Zap'],
    ['Flash Fill…',flashDialog,'Zap'],
    ['Sort range…',sortPanel,'ArrowDownWideNarrow'],
    ...((tableAt()||current()).sortState?[['Reapply sort',reapplySort,'ArrowDownWideNarrow']]:[]),
    ...((tableAt()||current()).filterSort?[['Reapply filter sort',()=>reapplySort(true),'ArrowDownWideNarrow']]:[]),
    ['Sort selection A → Z',()=>sortRange(1),'ArrowDown'],['Sort selection Z → A',()=>sortRange(-1),'ArrowUp'],
    ['Filter column '+col(a.x)+'…',()=>filterPanel(),'ListFilter'],
    ['Advanced filter…',advancedPanel,'ListFilter'],
    ...(filters.length?[['Reapply filters',reapplyFilters,'RefreshCw'],['Clear filters ('+filters.length+')',clearFilters,'X']]:[]),
    ['Subtotal…',subtotalPanel,'SquareFunction'],
    ...outlineItems(),
    ['Calculation options…',calculationPanel,'RefreshCw'],
    ['Data analysis…',analysisPanel,'ChartNoAxesCombined'],
    ['Consolidate…',consolidatePanel,'Layers3'],
    ['Data model…',modelPanel,'Database'],
    ['Import model tables…',importModelPanel,'TableProperties'],
    ['Connected formulas…',connectedPanel,'DatabaseZap'],
    ['Live summary…',liveSummaryPanel,'SquareFunction'],
    ['What-if analysis…',whatIfPanel,'SlidersHorizontal'],
    ['Solver…',solverPanel,'Binary'],
    ['Forecast sheet…',forecastPanel,'ChartColumnIncreasing'],
    ...pivotDetailItems(),
    [selectedPivot()?'Edit pivot table…':'Pivot table…',()=>pivotPanel(),'TableProperties'],
    ...(!selectedPivot()?.filterOnly?[['PivotTable Fields…',()=>pivotFieldsPanel(),'PanelLeft']]:[]),
    ...(selectedPivot()?[['Refresh pivot table',()=>refreshPivot(selectedPivot()),'RotateCcw']]:[]),
    ...(!pivotAt()&&selectedPivot()&&!selectedPivot().filterOnly&&!selectedPivot().live?
      [['Recalculate pivot values',()=>recalculatePivot(selectedPivot()),'RefreshCw']]:[]),
    ...(pivotAt()?[['Convert pivot to cells…',()=>convertPivot(pivotAt()),'Table2']]:[]),
    ...(model.pivots?.[book.index]?.length?[[book.pivotReferences===false?'Generate GETPIVOTDATA':'Use direct pivot references',()=>{
      change(()=>{book.pivotReferences=book.pivotReferences===false},true);
      notice(book.pivotReferences?'Clicking a pivot value inserts GETPIVOTDATA.':'Clicking a pivot value inserts its address.');
    },'SquareFunction']]:[]),
    ['Summarize by first column',pivot,'Sigma'],['Named ranges…',()=>namedRanges(el),'Tags'],
    ['Data validation…',()=>validationPanel(),'ListChecks'],
    ...(current().validations?.length?[[validationMarkers.has(current())?'Clear validation circles':'Circle invalid data',circleInvalidData,'ListChecks']]:[]),
    ['Add dropdown…',addDropdown,'ChevronDown'],
    ['Remove dropdown',()=>format({choices:null})],['Conditional formatting…',()=>conditionalPanel(),'Palette'],
    ...(model.imageRequests?.length||book.imageSources?.length||pictureFailures.get(book)?.size?[['Workbook pictures…',pictureSources,'FileImage']]:[]),
    ['Workbook links…',workbookLinksPanel,'Link'],['Date & region…',dateOrderPanel],['Remove duplicates…',removeDuplicates,'Copy'],['Split text to columns…',splitColumn,'TableColumnsSplit'],
    ['Find and replace…',()=>findCells(true),'Replace']
  ]);
}
function excelString(text){
  return '"'+String(text).replaceAll('"','""')+'"';
}
function pivotCriterion(value){
  return excelString('='+value.replace(/[~*?]/g,'~$&'));
}
