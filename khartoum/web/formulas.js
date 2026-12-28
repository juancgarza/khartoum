"use strict";
// The function reference is MIT-licensed English metadata from the matching
// @ironcalc/workbook release. See index-functions.cjs and the bundled notices.
const excelFunctions=FUNCTION_INDEX;
// Local behavior and additions since the metadata snapshot.
excelFunctions.AREAS=[7,[['reference','A range, a defined name or a group of references in parentheses.']],
  'Count separate areas. A space between references selects their intersection.','=AREAS((A2:A10,C2:C10))'];
excelFunctions.INDEX=[7,[['reference','An array, one range or several ranges on the same worksheet.'],
  ['row_num','Row within the chosen area. Use zero for all rows.'],
  ['[column_num]','Column within the area. Use zero for all columns.'],
  ['[area_num]','Choose an area by number, starting at 1. Defaults to the first area.']],
  'Return the value or reference at a position. Pair with MATCH to locate a row.','=INDEX((A2:B6,D2:E6),2,1,2)'];
for(const name of ['XLOOKUP','XMATCH']){
  const [,args]=excelFunctions[name];
  args.splice(-2,2,
    ['[match_mode]','0 exact, -1 next smaller, 1 next larger, 2 wildcard, 3 case-sensitive regular expression.'],
    ['[search_mode]','1 from the start, -1 from the end. For sorted ranges use 2 ascending or -2 descending. Pattern searches use 1 or -1.']);
}
excelFunctions.XLOOKUP[3]='=XLOOKUP("^KH-[0-9]+",A2:A100,B2:B100,"Missing",3,-1)';
excelFunctions.XMATCH[3]='=XMATCH(42,A2:A100,0,2)';
excelFunctions.VLOOKUP[1][2][1]='Column number starting at 1. Use {2,3} to return two columns.';
excelFunctions.VLOOKUP[3]='=VLOOKUP(E2:E4,A2:C100,{2,3},FALSE)';
excelFunctions.HLOOKUP[1][2][1]='Row number starting at 1. Use {2;3} to return two rows.';
excelFunctions.HLOOKUP[3]='=HLOOKUP(B5:D5,B1:K3,{2;3},FALSE)';
excelFunctions.CHOOSE=[7,[['index_num','One or more positions starting at 1. Fractions are truncated.'],
  ['value1','A value or range to return.'],['[value2], …','Additional choices, up to 254 in all.']],
  'Pick values by position. Use {1,2} to put two columns side by side.','=CHOOSE({1,2},B2:B8,A2:A8)'];
excelFunctions.IFS=[6,[['logical_test1','A condition or a range of conditions.'],
  ['value_if_true1','Result for the first match.'],['[logical_test2, value_if_true2], …','More conditions and results. End with TRUE and a result for a fallback.']],
  'Test conditions in order for each cell. A missing match returns #N/A.','=IFS(A2:A8>=90,"A",A2:A8>=80,"B",TRUE,"C")'];
excelFunctions.SWITCH=[6,[['expression','The value or range to compare.'],['value1','A value to match.'],
  ['result1','Result for that match.'],['[value2, result2], …','Optional pairs of values and results.'],['[default]','Return this when no value matches.']],
  'Return the first matching result for each value. Without a default, unmatched values return #N/A.','=SWITCH(A2:A8,"F","Fri","S","Sat","Other")'];
excelFunctions.HYPERLINK=[7,[['link_location','A web address, mailto address or workbook destination starting with #.'],
  ['[friendly_name]','Text to display instead of the destination.']],
  'Create a link in a cell. Edit the formula to change its destination.','=HYPERLINK("#Sheet1!A1","Back to top")'];
excelFunctions.AGGREGATE=[9,[
  ['function_num','1–11 use the SUBTOTAL order. 12 is median, 13 mode, 14 large, 15 small, 16–19 percentile and quartile (inclusive, then exclusive).'],
  ['options','0–3 skip nested totals, 4–7 include them. Add 1 to skip hidden rows and 2 to skip errors.'],
  ['ref1','Reference or array to summarize.'],['[ref2 or k]','An additional range, or the required rank, percentile or quartile for functions 14–19.']
],'Summarize values with control over hidden rows, errors and nested summaries.','=AGGREGATE(14,6,B2:B12,2)'];
const etsSeries=[['values','Observed numbers in timeline order.'],['timeline','Matching time values, calendar dates or equally spaced indices.']];
const etsPeriod=['[seasonality]','1 to detect a cycle, 0 for trend only, or the length of a cycle (2–8,760).'];
const etsOptions=[['[data_completion]','Fill missing points with the average of their neighbors (1), or with zero (0).'],
  ['[aggregation]','Duplicate dates use 1 average, 2 count, 3 counta, 4 max, 5 median, 6 min, 7 sum.']];
const etsTarget=['target_date','One date, an index, or an array of forecast dates.'];
excelFunctions['FORECAST.ETS']=[9,[etsTarget,...etsSeries,etsPeriod,...etsOptions],
  'Forecast values using exponential smoothing with additive trend and seasonality.','=FORECAST.ETS(A26,B2:B25,A2:A25)'];
excelFunctions['FORECAST.ETS.CONFINT']=[9,[etsTarget,...etsSeries,['[confidence_level]','Coverage as a fraction, 95% by default.'],etsPeriod,...etsOptions],
  'Return the distance from the forecast to each confidence bound.','=FORECAST.ETS.CONFINT(A26,B2:B25,A2:A25,95%)'];
excelFunctions['FORECAST.ETS.SEASONALITY']=[9,[...etsSeries,...etsOptions],
  'Detect the length of a seasonal cycle. A result of 0 means no repeating cycle was found.','=FORECAST.ETS.SEASONALITY(B2:B25,A2:A25)'];
excelFunctions['FORECAST.ETS.STAT']=[9,[...etsSeries,['statistic_type','1 alpha, 2 beta, 3 gamma, 4 MASE, 5 SMAPE, 6 MAE, 7 RMSE, 8 timeline step.'],etsPeriod,...etsOptions],
  'Inspect a forecast model and its error statistics.','=FORECAST.ETS.STAT(B2:B25,A2:A25,7)'];
const cubeConnection=['connection','"ThisWorkbookDataModel" or the name of a worksheet table. Set relationships in Data → Data model.'];
const cubeCaption=['[caption]','Optional label. Other cube functions still use the underlying member or set.'];
const cubeExpression=['member_expression','A bracketed member name, tuple or reference to one or more members.'];
const cubeSetExpression=['set_expression','A set expression, a CUBESET reference or a range of members.'];
excelFunctions.CUBEMEMBER=[11,[cubeConnection,cubeExpression,cubeCaption],
  'Look up a member or tuple in a local table model.','=CUBEMEMBER("Sales","[Sales].[Region].&[West]","West coast")'];
excelFunctions.CUBEMEMBERPROPERTY=[11,[cubeConnection,cubeExpression,['property','MEMBER_KEY, MEMBER_CAPTION, MEMBER_UNIQUE_NAME or a field on a unique record.']],
  'Read the key, caption or another property of a cube member.','=CUBEMEMBERPROPERTY("Sales",B2,"MEMBER_KEY")'];
excelFunctions.CUBESET=[11,[cubeConnection,cubeSetExpression,cubeCaption,
  ['[sort_order]','0 source order, 1–2 by measure, 3–4 by caption, 5–6 by value. Odd numbers ascend, even numbers descend.'],
  ['[sort_by]','Measure or tuple for orders 1 and 2.']],
  'Group members into an ordered set for filtering and ranking.','=CUBESET("Sales","[Sales].[Region].Members","Top regions",2,"[Measures].[Sum of Amount]")'];
excelFunctions.CUBESETCOUNT=[11,[['set','A CUBESET formula or reference.']],
  'Count the tuples in a cube set.','=CUBESETCOUNT(B2)'];
excelFunctions.CUBERANKEDMEMBER=[11,[cubeConnection,cubeSetExpression,['rank','One-based position. Use SEQUENCE to spill several ranks.'],cubeCaption],
  'Return a member or tuple at the requested position.','=CUBERANKEDMEMBER("Sales",B2,SEQUENCE(CUBESETCOUNT(B2)))'];
excelFunctions.CUBEVALUE=[11,[cubeConnection,['[member_expression1]','A measure, member, tuple or set.'],['[member_expression2]…','Additional filters from other fields.']],
  'Calculate a measure where all filters intersect.','=CUBEVALUE("Sales","[Measures].[Sum of Amount]",A5)'];
excelFunctions.CUBEKPIMEMBER=[11,[cubeConnection,['kpi_name','The base name of a local measure.'],['kpi_property','1 value, 2 Goal, 3 Status, 4 Trend, 5 Weight, 6 Current Time Member. Name each measure with this suffix.'],cubeCaption],
  'Select a KPI measure to use in CUBEVALUE.','=CUBEKPIMEMBER("Sales","Revenue",2,"Target")'];
excelFunctions.GETPIVOTDATA=[7,[
  ['data_field','Value caption or source field, such as "Sum of Sales" or "Sales".'],
  ['pivot_table','A cell or named range inside the PivotTable.'],
  ['[field1]','Name of a row, column or filter field.'],['[item1]','Visible item. Repeat in pairs for additional fields.']
],'Read a visible subtotal or detail value by field name. Omit field pairs for a grand total.','=GETPIVOTDATA("Sales",Pivot!$A$1,"Region","East")'];
excelFunctions.IMAGE=[7,[
  ['source','An HTTPS picture address. Review web sources under Data → Workbook pictures.'],
  ['[alt_text]','Describe this picture for screen readers.'],['[sizing]','0 fit, 1 stretch, 2 original size, 3 custom size.'],
  ['[height]','Custom height in pixels.'],['[width]','Custom width in pixels.']
],'Display a picture from an approved source in a cell.','=IMAGE(A2,B2,3,,90)'];
excelFunctions.PHONETIC=[10,[['reference','A cell or contiguous range. Set readings with Format → Phonetic guide.']],
  'Read pronunciation guides and keep unannotated text.','=PHONETIC(A2)'];
excelFunctions.FILTERXML=[7,[
  ['xml','An XML string or a cell containing XML. External declarations are rejected.'],
  ['xpath','A path such as //item, /list/item[2]/@price or //item[@id=\'A\']. Supports common XPath selectors.']
],'Read elements or attributes from local XML into a vertical array.','=FILTERXML("<list><item>Feed</item><item>Hay</item></list>","//item")'];
excelFunctions.BAHTTEXT=[10,[['number','The amount in baht. Round to the nearest satang.']],
  'Spell a currency amount in Thai.','=BAHTTEXT(1234.5)'];
excelFunctions.ENCODEURL=[10,[['text','Text to encode as a single URL component.']],
  'Percent-encode UTF-8 text, including spaces, slashes and query punctuation.','=ENCODEURL("red & gold")'];
excelFunctions.ASC=[10,[['text','Full-width text.']],
  'Convert full-width characters to half width in East Asian formula regions.','=ASC("Ａ１ カタカナ")'];
excelFunctions.DBCS=[10,[['text','Half-width text.']],
  'Convert to full width in East Asian formula regions. Use ASC to reverse the conversion.','=DBCS("A1 ｶﾀｶﾅ")'];
excelFunctions.JIS=[10,[['text','Half-width Latin or Japanese text.']],
  'Convert to full-width Latin characters and katakana in any formula region.','=JIS("A1 ｶﾀｶﾅ")'];
excelFunctions.EUROCONVERT=[4,[
  ['number','Amount to convert.'],['source','Three-letter currency code, for example FRF.'],
  ['target','EUR, ATS, BEF, DEM, ESP, FIM, FRF, GRD, IEP, ITL, LUF, NLG, PTE or SIT.'],
  ['[full_precision]','Use TRUE to keep the full result.'],['[triangulation_precision]','Round the intermediate euro amount to at least three decimal places.']
],'Convert historic euro-area currencies at the fixed adoption rates.','=EUROCONVERT(1.2,"DEM","EUR")'];
excelFunctions.ENTITY=[7,[
  ['text','Label to display in the cell.'],['field_names','One name, or a range of field names.'],
  ['field_values','A value, or values matching the names. Repeat the name and value pair to add more fields.']
],'Store a labeled set of typed fields in one cell. Read a field with a dot, for example A2.Price.','=ENTITY("Hay","Price",4.5,"Units",10)'];
excelFunctions.FIELDVALUE=[7,[
  ['value','A cell or an expression with fields.'],['field_name','Name of the field, as text or a cell reference.']
],'Read a field by name. Returns #FIELD! for an unknown field.','=FIELDVALUE(A2,"Unit price")'];
excelFunctions.FORMATNUMBER=[10,[
  ['value','A number or range of numbers.'],['[number_format]','An Excel format code. Omit to remove the preferred format.']
],'Set the display format of a number while keeping its exact value for calculations.','=FORMATNUMBER(12.5,"$0.00")'];
const summaryArguments=[
  ['values','One or more columns to summarize, with one entry per input row.'],
  ['function','Use SUM, COUNT, AVERAGE, PERCENTOF, a LAMBDA, or several functions in HSTACK or VSTACK.'],
  ['[field_headers]','0 for data only, 1 to skip headers, 2 to generate them, 3 to keep the source headings.']
];
const totalDepth='Use 0 for no totals, 1 for a total, or 2 for subtotals too. Negative values put totals first.';
const sortFields='Sort by field number. Negative numbers reverse the order. Measures follow the grouping fields.';
const rowFilter=['[filter_array]','Include the rows marked TRUE in a single column of the same height.'];
excelFunctions.GROUPBY=[7,[
  ['row_fields','One or more columns of group labels.'],...summaryArguments,
  ['[total_depth]',totalDepth],['[sort_order]',sortFields],rowFilter,
  ['[field_relationship]','Use 0 to keep groups nested or 1 for independent sorting without subtotals.']
],'Summarize rows in a report that grows with the source.','=GROUPBY(A2:A20,D2:D20,SUM,,,-2)'];
excelFunctions.PIVOTBY=[7,[
  ['row_fields','One or more columns of labels down the left.'],['col_fields','Categories to display across the top.'],...summaryArguments,
  ['[row_total_depth]',totalDepth],['[row_sort_order]',sortFields],['[col_total_depth]',totalDepth],['[col_sort_order]',sortFields],rowFilter,
  ['[relative_to]','For PERCENTOF or a two-argument LAMBDA, use 0 for column, 1 for row, 2 for grand total, 3 for parent column or 4 for parent row.']
],'Build a live cross-tabulation from matching rows and columns.','=PIVOTBY(A2:A20,B2:B20,D2:D20,SUM)'];
const historyProps=['Date','Close','Open','High','Low','Volume'];
excelFunctions.STOCKHISTORY=[4,[
  ['stock','A symbol in your PriceHistory table, including the exchange prefix if needed.'],
  ['start_date','First period to include.'],['[end_date]','Last period to include. Defaults to start_date.'],
  ['[interval]','0 daily, 1 weekly, 2 monthly.'],['[headers]','0 none, 1 column names, 2 symbol and column names.'],
  ...historyProps.map((_,i)=>['[property'+i+']',historyProps.map((p,k)=>k+' '+p).join(', ')+'. Defaults to Date and Close.'])
],'Read historical prices from a local sheet or table. Set up a source under Data → Connected formulas.','=STOCKHISTORY("RACE",DATE(2025,1,1),DATE(2025,3,31),2)'];
excelFunctions.RTD=[7,[['progID','Topic provider identifier. Defaults to Khartoum if the table has no ProgID column.'],
  ['server','Server label, or empty for a local topic.'],['topic1','Topic name.'],['[topic2]','More topics in order.']],
  'Read the latest matching value from a local RealTime table or linked query. No COM add-in runs.','=RTD("Khartoum",,"RACE","Last")'];
const importPath=['path','Exact file label. Attach a local copy under Data → Text file sources.'];
const rowLimits=[['[skip_rows]','Skip this many records. Use a negative number to omit the last records.'],
  ['[take_rows]','Rows to keep after skipping. A negative number returns the last rows.']];
const importLocale=['[locale]','A regional code such as en-US, en-GB, de-DE or fr-FR.'];
excelFunctions.IMPORTCSV=[1,[importPath,...rowLimits,importLocale],
  'Read a saved UTF-8 CSV file as a dynamic array.','=IMPORTCSV("sales.csv",1,-10)'];
excelFunctions.IMPORTTEXT=[1,[importPath,['[delimiter]','Tab by default. Enter a string or fixed-width breaks such as {2,5}.'],
  ...rowLimits,['[encoding]','Match the encoding selected when attaching the file. Defaults to UTF-8.'],importLocale],
  'Read a saved text file as a dynamic array.','=IMPORTTEXT("results.txt","|",1,,65001,"de-DE")'];
excelFunctions.WEBSERVICE=[5,[['url','HTTPS address up to 2,048 characters.']],
  'Use a reviewed text response. Load or replace it in Data → Connected formulas.','=WEBSERVICE(A2)'];
excelFunctions.TRANSLATE=[10,[['text','Text or an array of text.'],['[source_language]','Optional language code. Omit to detect.'],
  ['[target_language]','Language code. Defaults to the browser language.']],
  'Translate with a local phrasebook or a reviewed browser translation.','=TRANSLATE(A2,"es","en")'];
excelFunctions.DETECTLANGUAGE=[10,[['text','Text or an array of text.']],
  'Return a language code from a phrasebook or browser detection. See Data → Connected formulas.','=DETECTLANGUAGE(A2)'];
const categories=['Compatibility','Database','Dates','Engineering','Finance','Information','Logic','Lookup','Math','Statistics','Text','Cube'];
// Excel accepts a function name in place of a complete LAMBDA.
for(const [name,short,arity] of [
  ['BYROW','=BYROW(B2:G9,SUM)','one row'],
  ['BYCOL','=BYCOL(B2:G9,MAX)','one column'],
  ['REDUCE','=REDUCE(,B2:B9,PRODUCT)','the accumulator and next value'],
  ['SCAN','=SCAN(0,B2:B9,SUM)','the accumulator and next value'],
  ['MAP','=MAP(A2:A9,B2:B9,MAX)','one item per input array'],
  ['MAKEARRAY','=MAKEARRAY(4,3,PRODUCT)','the row and column numbers']
]){
  const fn=excelFunctions[name];
  fn[1].at(-1)[1]='Use a LAMBDA or a function name that accepts '+arity+'.';
  fn[3]=short;
}
excelFunctions.REDUCE[1][0]=['[initial_value]','Omit to start with the first element and process the rest.'];
excelFunctions.SCAN[1][0]=['[initial_value]','Starting value for the running result. Defaults to zero.'];
const arrayFunctions=new Set('IMPORTCSV IMPORTTEXT FILTERXML GROUPBY PIVOTBY BYCOL BYROW MAKEARRAY MAP REDUCE SCAN CHOOSECOLS CHOOSEROWS DROP EXPAND FILTER HSTACK SORT SORTBY TAKE TOCOL TOROW TRANSPOSE TRIMRANGE UNIQUE VSTACK WRAPCOLS WRAPROWS RANDARRAY SEQUENCE'.split(' '));
// Spreadsheet-style helpers use actual named LAMBDAs. The workbook only needs
// definitions for helpers it uses, and the definitions travel with XLSX output.
const adapters={
  ARRAYFORMULA:['data','data','Return an expression as a dynamic array.','=ARRAYFORMULA(A2:A6*B2:B6)'],
  ARRAY_CONSTRAIN:['data, num_rows, num_cols','TAKE(data,num_rows,num_cols)','Take the first rows and columns of an array.','=ARRAY_CONSTRAIN(A2:D15,3,2)'],
  COUNTUNIQUE:['data','ROWS(UNIQUE(TOCOL(data)))','Count the distinct entries in one range or array.','=COUNTUNIQUE(A2:A8)'],
  FLATTEN:['data','TOCOL(data)','Stack the cells of a single rectangular range into one column.','=FLATTEN(A2:C4)'],
  JOIN:['delimiter, data','REDUCE("",data,LAMBDA(acc,item,IF(acc="",item,acc&delimiter&item)))','Join values in one range or array into a string.','=JOIN(", ",UNIQUE(A2:A8))'],
  REGEXMATCH:['text_value, pattern','REGEXTEST(text_value,pattern)','Test a string against a regular expression.','=REGEXMATCH("KH-204","^KH-[0-9]+$")'],
  SPLIT:['text_value, delimiter','TEXTSPLIT(text_value,delimiter,,TRUE)','Split text on the entire delimiter and skip empty parts.','=SPLIT("Feed / Tack"," / ")'],
  TO_TEXT:['data','data&""','Return a value as plain text.','=TO_TEXT(A2)'],
  ISBETWEEN:['data, low, high','AND(data>=low,data<=high)','Test whether a number falls within inclusive bounds.','=ISBETWEEN(A2,20,50)'],
  SPARKLINE:['data','LET(low,MIN(data),span,MAX(data)-low,REDUCE("",data,LAMBDA(acc,item,acc&UNICHAR(9601+IF(span=0,3,ROUND(7*(item-low)/span,0))))))','Show relative heights for one range as a series of block characters.','=SPARKLINE(B2:G2)'],
  ADD:['left_value, right_value','left_value+right_value','Add two values.','=ADD(1,2)'],
  MINUS:['left_value, right_value','left_value-right_value','Subtract one value from another.','=MINUS(5,2)'],
  MULTIPLY:['left_value, right_value','left_value*right_value','Multiply two values.','=MULTIPLY(3,4)'],
  DIVIDE:['left_value, right_value','left_value/right_value','Divide two values.','=DIVIDE(12,4)'],
};
function adapterDefinition(id){
  const [args,body]=adapters[id];
  return 'LAMBDA('+args.replaceAll(' ','')+','+body+')';
}
const injected=new WeakMap();
function installAdapters(m,v){
  if(!/^[=@+]/.test(v))return;
  let state=injected.get(m);
  if(!state){
    state={existing:new Set((book.names||[]).map(n=>n.name.toUpperCase())),added:new Set()};
    injected.set(m,state);
  }
  for(const match of v.matchAll(/\b([A-Za-z_][\w.]*)\s*\(/g)){
    const name=match[1].toUpperCase();
    if(!Object.hasOwn(adapters,name)||state.existing.has(name)||state.added.has(name))continue;
    m.newDefinedName(name,null,adapterDefinition(name));
    state.added.add(name);
  }
}
function definedByUser(m=model){
  return m.getDefinedNameList().filter(item=>!item.advancedAlias&&!injected.get(m)?.added.has(item.name.toUpperCase()));
}
completeArgumentNames(excelFunctions);
const catalog=Object.entries(excelFunctions).map(([name,[category,args,description,example]])=>({
  name,group:arrayFunctions.has(name)?'Arrays':categories[category]||'Compatibility',args,description,example,
})).concat(Object.entries(adapters).map(([name,[params,_,description,example]])=>({
  name,group:'Sheets helpers',args:params.split(', ').map(v=>[v,'']),description,example
})));
const builtInFunctions=new Map(catalog.map(item=>[item.name,item]));
function parameterName(value){
  return value.startsWith('[')&&value.endsWith(']')?value.slice(1,-1):value;
}
function lambdaSpec(formula){
  const match=/^=?LAMBDA\((.*)\)$/is.exec(formula);
  if(!match)return null;
  const parts=match[1].split(','),args=[];
  while(parts.length>1&&/^[\p{L}_][\p{L}\p{M}\p{N}_.]*$/u.test(parameterName(parts[0].trim())))args.push(parts.shift().trim());
  return {args,expression:parts.join(',').trim()};
}
function implemented(item){
  return item.group==='My functions'||item.group==='Sheets helpers'||bloodFunctions.has(item.name);
}
function functionCatalog(i=book.index){
  const local=visibleNames(i).flatMap(n=>{
    const spec=lambdaSpec(n.formula);
    return spec?[{name:n.name.toUpperCase(),group:'My functions',description:'='+spec.expression,args:spec.args.map(v=>[v,'']),definition:n}]:[];
  });
  const names=new Set(local.map(n=>n.name));
  return local.concat(catalog.filter(f=>!names.has(f.name)));
}
function hintFor(name){
  const item=builtInFunctions.get(name)||functionCatalog().find(n=>n.name===name);
  return item?.args.map(([arg])=>arg).join(formulaSeparator()+' ')||'';
}
function describeFunction(item){
  const info=$('functionInfo');
  info.replaceChildren();
  if(!item)return;
  const label=functionLabel(item);
  const name=element('h3','',label===item.name?label:label+' · '+item.name);
  const signature=element('code','signature',label+'('+item.args.map(([n])=>n).join(formulaSeparator()+' ')+')');
  info.append(name,element('small','',item.group),signature,element('p','',item.description));
  if(!implemented(item))info.append(element('strong','',"Reference only. This function is unavailable in this Blood build."));
  if(item.example)info.append(element('div','formula-example',localizedExample(item.example)));
  for(const [arg,text] of item.args){
    if(!text)continue;
    const row=element('p','definition');row.append(element('b','',arg),'  '+text);
    info.append(row);
  }
  info.scrollTop=0;
}
function showFunctions({guided}={}){
  const dlg=$('library'),list=$('functionList'),query=$('functionQuery'),groups=$('functionGroup');
  const items=functionCatalog(guided?.i);
  let selection=-1,results=[],accepted=false;
  const build=$('functionBuild');
  dlg.classList.toggle('guided',!!guided);
  build.onclick=()=>insert(results[selection],true);
  if(guided)dlg.addEventListener('close',()=>{
    if(!accepted)resumeFunctionInput(guided);
  },{once:true});
  groups.replaceChildren(new Option('All categories',''),new Option('Available in Blood','supported'),...Array.from(new Set(items.map(f=>f.group))).sort().map(g=>new Option(g,g)));
  function selectItem(i){
    if(!results.length){build.disabled=true;describeFunction(null);return}
    list.children[selection]?.classList.remove('on');
    selection=Math.max(0,Math.min(results.length-1,i));
    const item=results[selection];
    list.children[selection]?.classList.add('on');
    build.disabled=!implemented(item);describeFunction(item);
  }
  function insert(item,build=false){
    if(!item||!implemented(item))return;
    if(guided||build){
      const ctx=guided||functionContext();
      accepted=true;dlg.close();
      argumentDialog(item,ctx);
    }else{dlg.close();insertFunction(item.name)}
  }
  function search(){
    const q=query.value.trim().toLowerCase();
    const rank=f=>{
      const label=functionLabel(f).toLowerCase(),name=f.name.toLowerCase();
      return label===q?0:name===q?1:label.startsWith(q)||name.startsWith(q)?2:label.includes(q)||name.includes(q)?3:4;
    };
    results=items.filter(f=>(!groups.value||groups.value===f.group||(groups.value==='supported'&&implemented(f)))&&
      (functionLabel(f)+' '+f.name+' '+f.group+' '+f.description).toLowerCase().includes(q)).sort((a,b)=>rank(a)-rank(b)||Number(implemented(b))-Number(implemented(a))||functionLabel(a).localeCompare(functionLabel(b)));
    list.replaceChildren();
    for(const [i,f] of results.entries()){
      const label=functionLabel(f),btn=button(label,'',()=>insert(f));
      if(!implemented(f))btn.setAttribute('aria-disabled','true');
      btn.append(label,element('small','',implemented(f)?label===f.name?f.group:f.name:'Reference only'));
      // Filtering can move results underneath a stationary mouse. Keep
      // the keyboard choice until the pointer actually moves.
      btn.onpointermove=e=>{if((e.movementX||e.movementY)&&selection!==i)selectItem(i)};
      btn.onfocus=()=>selectItem(i);list.append(btn);
    }
    if(!results.length)list.textContent='No matching functions';
    $('functionCount').textContent=results.filter(implemented).length+' available · '+results.length+' listed';
    list.scrollTop=0;selectItem(0);
  }
  query.value='';query.oninput=groups.onchange=search;
  query.onkeydown=e=>{
    if(e.key==='Enter'){e.preventDefault();insert(results[selection])}
    if(['ArrowDown','ArrowUp'].includes(e.key)){
      e.preventDefault();selectItem(selection+(e.key==='ArrowDown'?1:-1));
      list.children[selection]?.scrollIntoView({block:'nearest'});
    }
  };
  $('defineFunction').onclick=()=>{dlg.close();editDefinedName(null,true)};
  $('manageNames').onclick=()=>{dlg.close();manageNames()};
  $('inspect').onclick=()=>{dlg.close();attempt(inspectFormula)};
  search();guardedFocus(()=>{dlg.showModal();query.focus()});
}
function editDefinedName(prior,lambda){
  const spec=prior?lambdaSpec(prior.formula):null;
  const comment=textInput('Comment',prior?.comment||'');
  comment.maxLength=255;
  const sep=formulaSeparator(),list=sep+' ',separatorName=sep===','?'commas':'semicolons';
  const name=textInput('Name',prior?.name||(lambda?'ADD_TAX':'')),params=textInput('Parameters',(spec?.args||['amount','rate']).join(list));
  const range=lambda||prior?'':selectionNameFormula();
  const initial=localExpression(prior?.formula||(lambda?'ROUND(amount*(1+rate),2)':range),prior?.scope??book.index);
  const expression=textInput('Formula','='+(spec?frameArguments(initial,functionFrames(initial)[0]).at(-1):initial),'textarea');
  expression.className='expression';
  const scope=selectInput('Scope',[['','Entire workbook'],...book.sheets.map((s,i)=>[i,s.name])],prior?.scope??'');
  scope.disabled=!!prior;
  const usage=element('code','signature');
  const p=panel(prior?'Edit '+prior.name:lambda?'New reusable function':'Define a name','Save',()=>{
    const id=name.value.trim(),args=params.value.split(/[,;]/).map(arg=>arg.trim()).filter(Boolean);
    const body=expression.value.trim().replace(/^=/,''),local=scope.value===''?null:+scope.value;
    if(!id||!body)throw Error('A name and formula are required.');
    if(builtInFunctions.has(standardFunctionName(id.toUpperCase()))&&prior?.name.toUpperCase()!==id.toUpperCase())throw Error('That name is already used by a built-in function.');
    if(lambda){
      const labels=args.map(parameterName),first=args.findIndex(x=>x.startsWith('['));
      if(args.length>253||labels.some(x=>x.length>255||!/^[\p{L}_][\p{L}\p{M}\p{N}_]*$/u.test(x)||isA1Address(x)||/^(?:TRUE|FALSE)$/i.test(x))||new Set(labels.map(x=>x.toLowerCase())).size!==args.length)
        throw Error('Use distinct parameter names, separated by '+separatorName+'. Avoid cell addresses and logical constants.');
      if(first>=0&&args.slice(first).some(x=>!x.startsWith('[')))throw Error('Put optional parameters after all required parameters.');
    }
    const formula=savedExpression(lambda?'LAMBDA('+[...args,body].join(sep)+')':body,local??book.index);
    if(!prior)model.isValidDefinedName(id,local,formula);
    change(()=>{
      if(prior)model.updateDefinedName(prior.name,prior.scope,id,local,formula,comment.value.trim());
      else model.newDefinedName(id,local,formula,false,comment.value.trim());
      refreshFormulas();
    });
    notice('Saved '+id+' · '+usage.textContent);
  });
  const show=()=>{usage.textContent='='+name.value.trim()+(lambda?'('+params.value.trim()+')':'')};
  name.oninput=params.oninput=show;show();
  p.content.append(group(labelled('Name',[name]),labelled('Scope',[scope])));
  if(lambda)p.content.append(labelled('Parameters',[params]));
  p.content.append(labelled('Formula',[expression]),labelled('Comment',[comment]),usage,element('small','',lambda?'Put optional parameters last, in brackets. For example, amount'+list+'[rate]. Use ISOMITTED(rate) to check if the caller left it out.':'Use a formula or absolute addresses. Separate ranges with '+separatorName+'.'));
  p.open(name);
}
function directReferences(v,origin,x,y,usedNames=new Set()){
  if(!v||!/^[@=+]/.test(v))return [];
  const refs=[];
  for(const item of structuredTokens(inputText(v))){
    const source=structuredTarget(item,origin,x,y);
    if(!source)continue;
    const range=tableReferenceRange(source.table,item.spec,y);
    if(range)refs.push({i:source.i,range});
  }
  for(const {token} of tokensOf(inputText(v))){
    const obj=token.Reference||token.Range;
    if(obj){
      const start=obj.left||obj,end=obj.right||obj;
      const range=[Math.min(start.column,end.column)-1,Math.min(start.row,end.row)-1,Math.max(start.column,end.column)-1,Math.max(start.row,end.row)-1];
      const span=obj.sheet?.includes(':')&&spanIndices(obj.sheet,book.sheets.map(s=>s.name));
      if(span){
        for(let i=span[0];i<=span[1];i++)refs.push({i,range});
      }else{
        const i=!obj.sheet?origin:book.sheets.findIndex(s=>s.name.toLowerCase()===obj.sheet.toLowerCase());
        if(i>=0)refs.push({i,range});
      }
    }else if(token.local)continue;
    else if(token.Ident&&!token.call&&!token.sheet&&tableByName(token.Ident)){
      const source=tableByName(token.Ident);
      refs.push({i:source.i,range:tableBody(source.table)});
    }else if(token.Ident&&book.names?.length){
      const n=lookupDefinition((token.sheet?quoteSheet(token.sheet)+'!':'')+token.Ident,origin);
      if(!n||usedNames.has(n)||usedNames.size>=128)continue;
      usedNames.add(n);
      refs.push(...directReferences('='+n.formula.replace(/^=/,''),n.scope??origin,x,y,usedNames));
    }
  }
  return refs;
}
function inspectFormula(){
  const x=a.x,y=a.y,origin=book.index,id=displayedAddress([x,y,x,y]),v=cellSource(x,y);
  const p=panel('Cell inspector · '+id,null);
  p.footer.lastChild.textContent='Close';
  const list=(title,refs)=>{
    const el=element('div','relations');
    for(const {i,range} of refs.slice(0,150)){
      const label=sheetPrefix(book.sheets[i].name)+selectionAddress(range);
      const result=model.getFormattedCellValue(i,range[1]+1,range[0]+1);
      const btn=action(sheetPrefix(book.sheets[i].name)+displayedAddress(range),()=>{p.dialog.close();goTo(label)},'relation');
      btn.append(element('small','',result));
      el.append(btn);
    }
    if(refs.length>150)el.append(element('small','',refs.length-150+' more addresses'));
    if(!refs.length)el.append(element('small','','None'));
    return labelled(title+' ('+refs.length+')',[el]);
  };
  const precedents=directReferences(v,origin,x,y),downstream=[];
  for(const [i,s] of book.sheets.entries())for(const [cx,cy,source] of entries(s)){
    if(directReferences(source,i,cx,cy).some(dep=>dep.i===origin&&inRect(x,y,dep.range)))downstream.push({i,range:[cx,cy,cx,cy]});
  }
  const result=valueAt(x,y);
  p.content.append(element('code','signature',concealedCell(current(),x,y)?'(hidden)':editorFormula(v,x,y)||'(empty)'),element('p','','Result · '+result));
  if(errorsByValue[result])p.content.append(element('div','problem',errorsByValue[result]));
  p.content.append(list('References in this formula',precedents),list('Formulas referring to this cell',downstream),
    element('small','','Shows direct references and named ranges. Addresses assembled at runtime may be absent.'));
  if(auditSource(auditId()))p.footer.prepend(
    action('Explain',()=>{p.dialog.close();openExplanation()},'outline','BookOpenText'),
    action('Evaluate',()=>{p.dialog.close();evaluationPanel()},'outline','Play'));
  p.footer.prepend(action('Edit cell',()=>{p.dialog.close();startEdit()},'outline'));
  p.open();
}
function toggleFormulaDisplay(){
  change(()=>current().showFormulas=!current().showFormulas,true);
}
