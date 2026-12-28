'use strict';
// The local CLI, MCP server and worksheet all use these definitions. The
// dispatcher checks the same constraints even when there is no MCP client.
class WorkbookToolError extends Error {}
function agentRequire(ok,message){
  if(!ok)throw new WorkbookToolError(message);
}
const agentDateSettings=2*calendarLanguages.length;
const agentContracts=(()=>{
  const text=(maxLength,description)=>({type:'string',minLength:1,maxLength,description});
  const count=(minimum,maximum,description)=>({type:'integer',minimum,maximum,description});
  const choice=(values,description)=>({type:'string',enum:values,description});
  const list=(items,maxItems,description)=>({type:'array',items,minItems:1,maxItems,description});
  const shape=(properties,required=[])=>({type:'object',properties,required,additionalProperties:false});
  const field=text(255,'One visible column heading. Copy its exact name.');
  const sheet=text(31,'Worksheet name exactly as returned by overview.');
  const address=text(80,'One worksheet cell, for example Plan!G5 or Sales team!B3.');
  const range=text(96,'One worksheet range with two A1 corners, for example Orders!A1:F23. A single address is also valid.');
  const limit=count(1,32,'Maximum items to return. Defaults to 12.');
  const offset=count(0,10000000,'Skip this many matches for pagination.');
  const ledger=shape({range,table:text(255,'One table name from overview. Choose either table or range.'),
    keys:list(field,4,'One to four columns forming the key in matching order.'),
    amount:text(255,'Optional numeric amount field. Set on both sides to compare totals.')
  },['keys']);
  const version=shape({
    table:text(255,'Choose one named table with all rows visible, or use range.'),range,
    keys:list(field,4,'Exact key columns in the same order on both sides.'),
    fields:list(field,63,'Fields outside the keys. Pair by position with the fields in the other version.')
  },['keys','fields']);
  const includeReplacement={type:'boolean',description:'Permit one upstream scalar formula replaced by a literal or blank, or the reverse. This counts as the only formula change. No formula text or replacement value is returned. A proposal always keeps the current definition.'};
  const includeCalendar={type:'boolean',description:'Also permit date or time results with the same type and Excel date system on both sides. Numeric results and goals for these cells use original Excel serial days, with fractions for times. Calendar inputs stay private.'};
  const calendar=shape({resultType:choice(['date','time'],'Type of the existing input. Values are original Excel serial days.'),
    dateSystem:choice(['1900','1904'],'Workbook epoch. Required on serial edits, including elapsed time.')},['resultType','dateSystem']);
  const values={anyOf:[{type:'number'},{type:'boolean'}]};
  const expectation={
    expected:{anyOf:[...values.anyOf,{type:'string',minLength:0,maxLength:160},{type:'null'}],
      description:'A number, boolean, exact text or null for blank. Use rule error to match an Excel error code.'},
    rule:choice(['equals','minimum','maximum','error'],'Default equals. Minimum and maximum are inclusive.'),
    tolerance:{type:'number',minimum:0,description:'Optional absolute tolerance for numeric equals only.'}
  };
  const record={
    table:text(255,'One named table. All rows must be visible.'),
    keys:list(shape({field,equals:{anyOf:[...values.anyOf,text(160,'Exact text'),shape({date:text(10,'YYYY-MM-DD for a whole calendar day.')},['date'])],
      description:'Exact typed key. Case and spaces matter. Never convert an ID with leading zeros to a number.'}},['field','equals']),
      4,'One to four conditions that together identify exactly one row.')
  };
  const axis=choice(['both','down','across'],'Scan both directions by default. Down compares rows and across compares columns.');
  const watch=list(address,8,'Output cells to recalculate and compare.');
  const tool=(description,fields,required)=>({description,inputSchema:shape(fields,required)});
  return {
    overview:tool('Start here. List permitted worksheets, used ranges, counts and a sample of table headings.',
      {sheet,limit,offset}),
    read_range:tool('Read up to 128 visible cells with their typed results and display text. Source formulas require a grant at startup.',
      {range},['range']),
    check_cells:tool('Check one to 24 visible workbook values against explicit expectations. Compare raw typed results. Mismatches return the actual results for review.',
      {checks:list(shape({address,
        ...expectation
      },['address','expected']),24,'Evaluate every condition without changing any cells.')},['checks']),
    read_record:tool('Find a single record by exact key and read the requested fields wherever it moved. Missing and multiple matches stop the lookup.',
      {...record,fields:list(field,24,'Columns to read on the matching row.')},['table','keys','fields']),
    check_record:tool('Check typed values on one record by key. A missing or ambiguous record fails each check. Safe to save and replay after sorting.',
      {...record,checks:list(shape({field,...expectation},['field','expected']),24,'Check fields on the matching row.')},['table','keys','checks']),
    preview_record:tool('Simulate one change on a uniquely identified row. Give value and watch fields, or goal and output to solve for the input. Human review required. No edits are made.',
      {...record,input:field,value:values,output:field,goal:{type:'number',description:'Desired result of the output formula.'},
        watch:list(field,8,'Fields to recalculate on this row.')},['table','keys','input']),
    suggest_checks:tool('Suggest possible table rules from formulas and arithmetic. Reports support and counterexamples. Suggestions are not assertions. Confirm them with the user before saving checks.',
      {range,table:text(255,'One table name from overview. Provide either table or range.'),
        visibleOnly:{type:'boolean',description:'Set true to permit skipping hidden or filtered rows.'},offset,limit}),
    check_table:tool('Check all visible data rows of a table or a headed range. Return rule counts and source addresses. No cell values or edits. For Gross = Qty × Price use field Gross, rule product, left Qty, right Price.',
      {range,table:text(255,'One table name from overview. Provide either table or range.'),
        visibleOnly:{type:'boolean',description:'Set true to permit skipping hidden and filtered rows. Otherwise they stop the check.'},
        rules:list(shape({field,rule:choice(Object.keys(agentTableRules),'One rule to test in each data row. Unique requires a nonblank value.'),
          left:text(255,'Other column for equals. First operand for product, sum or difference.'),
          right:text(255,'Second column for product, sum or difference.'),
          value:{type:'number',description:'Inclusive numeric bound for minimum or maximum.'},
          tolerance:{type:'number',minimum:0,description:'Absolute numeric tolerance for equals, product, sum or difference. Defaults to zero.'}
        },['field','rule']),16,'Check each rule on every data row. Column names follow the visible headings.'),offset,limit},['rules']),
    compare_range:tool('Compare the same 1 to 4,096 visible worksheet positions with an operator-selected baseline. Requires formula access. Include whole arrays and spills. Return changed addresses and separate inputs, formula edits and recalculated outputs. Checks cover the full range. For a numeric formula, use explain_change on its address if granted.',
      {range,rule:choice(Object.keys(rangeReviewRules),'Default unchanged fails any change. formulas fails only formula edits, additions or removals. errors fails only new errors. values checks typed results.'),
        show:choice(['all','failed','inputs','formulas','results','numeric','errors'],'Page filter only. Default all changes. numeric is a numeric formula on both sides. errors includes new and cleared errors.'),
        tolerance:{type:'number',minimum:0,description:'Absolute tolerance for numbers. Dates, times and formula text are exact.'},
        requireSaved:{type:'boolean',description:'Require at least one formula and exact saved Excel results for every formula in both ranges. No tolerance is used for this safeguard.'},
        includeValues:{type:'boolean',description:'Include numbers, logical values and type labels. Other values are null. Formula source is never returned.'},limit,offset},['range']),
    compare_records:tool('Compare two table versions by exact typed keys. Moving a row alone passes. Reports changed field positions and counts without values or formulas.',
      {before:version,after:version,attached:{type:'boolean',description:'Use the operator-supplied reference workbook for before. Default compares two sources in this workbook.'},
        formulas:{type:'boolean',description:'Compare relative formula text too. Requires formula access.'},
        tolerance:{type:'number',minimum:0,description:'Absolute tolerance on numeric fields only, never keys. Default 0.'},
        status:choice(['issues','all','moved',...Object.keys(revisionLabels)],'Page filter. Defaults to issues. Counts include every group.'),offset,limit},
      ['before','after']),
    reconcile_tables:tool('Compare two tables or headed ranges using typed keys. Each group is one check. Returns counts, status and source addresses. No key text. Duplicates require review unless explicitly grouped.',
      {left:ledger,right:ledger,
        text:choice(['exact','fold','clean'],'Default exact. Fold ignores case. Clean also trims leading and trailing whitespace.'),
        duplicates:choice(['review','group'],'Default review. Group combines repeated keys and sums split payments.'),
        decimals:count(0,6,'Round each numeric amount to this many places before summing. Default unrounded.'),
        tolerance:{type:'number',minimum:0,description:'Inclusive absolute tolerance on the difference in totals. Default zero.'},
        visibleOnly:{type:'boolean',description:'Permit skipping hidden and filtered data rows on both sides.'},
        showAmounts:{type:'boolean',description:'Include totals and the left minus right difference in the response. Off by default.'},
        status:choice(Object.keys(reconciliationFilters),'Filter the example page. Defaults to exceptions. Every group contributes to the verdict.'),
        group:count(1,100000,'Inspect source rows for a returned group number. Omit status. Offset and limit then page through the members.'),
        offset,limit},['left','right']),
    find_cells:tool('Search visible cell values and displayed text for a literal substring. No regular expressions.',
      {text:text(120,'Text to find. Case is ignored.'),sheet,limit,offset},['text']),
    error_cells:tool('Locate visible cells with Excel errors, including errors in spilled results.',
      {sheet,limit,offset}),
    column_profile:tool('Count blanks, errors, duplicates and common values with Blood. Give a range or a table name. Hidden and filtered rows are omitted.',
      {range,table:text(255,'One table name from overview. Provide either table or range.'),
        headings:{type:'boolean',description:'Treat the first row of a range as headings. Defaults to true.'},
        rows:count(1,50000,'Maximum visible data rows. Defaults to 1,000.'),
        matchCase:{type:'boolean',description:'Group text by exact spelling. Defaults to true.'}}),
    summarize:tool('Aggregate all visible rows of a named table or headed range. To rank Gross by Section set field to Gross and by to Section. The first item has the largest value by default.',
      {table:text(255,'One table name from overview. Provide a table or range.'),range,
        question:text(1000,'Optional question such as Gross by Section or Top 3 Section by Seats. With a question, supply only a table or range and optional offset.'),
        field,by:text(255,'Optional group column. Omit for a single summary.'),
        aggregate:choice(['sum','average','min','max','median','rows'],'Default sum. For rows omit field.'),
        period:choice(['exact','day','month','quarter','year'],'Optional calendar grouping of the by column.'),
        order:choice(['desc','asc','label','source'],'Largest first by default. Use asc for smallest.'),
        where:shape({field,equals:{anyOf:[{type:'string',minLength:0,maxLength:255},...values.anyOf]}},['field','equals']),
        offset,limit}),
    audit_formulas:tool('Find gaps, hardcoded inputs and inconsistent formulas between matching visible neighbors. Scan one range of up to 50,000 cells. Suggestions require formula access. No edits are made.',
      {range,axis,limit,offset},['range']),
    worksheet_links:tool('Map visible formula links from input sheets to sheets that use them. Get counts and example addresses. Omit sheet for all links. With sheet, inspect direct links or choose more levels.',
      {sheet,direction:choice(['both','precedents','dependents'],'With sheet, choose its inputs (precedents), its dependents or both. Defaults to both.'),
        depth:count(1,1024,'With sheet, how many levels to follow. Defaults to one.'),limit,offset}),
    explain_record:tool('Find a record by exact key and explain the formula in a named field. Requires formula access. Stops for missing or ambiguous keys.',
      {...record,field,offset,limit},['table','keys','field']),
    preview_recovery:tool('Test a short list of known numbers in one shared input from trace_issues. For date or time edits supply the reported calendar and original Excel serial days. Supply independent expected numeric results. Only a unique solution clearing all visible errors and matching every checkpoint yields a proposal. Requires formula access, trace_issues, check_cells and preview_inputs. No edits.',
      {input:address,calendar,basis:choice(['errors','saved'],'Default errors. With saved require all visible results to agree with the original Excel file too.'),
        values:{...list({type:'number'},8,'Two to eight distinct candidate values supplied by the operator.'),minItems:2},
        checks:list(shape({address,expected:{type:'number'},tolerance:{type:'number',minimum:0,description:'Absolute tolerance. Defaults to exact.'}},['address','expected']),8,'Numeric checkpoints including dates as original Excel serial days. Include an affected formula that fails its checkpoint.'),
        includeResults:{type:'boolean',description:'Return numeric checkpoint results for each trial. Non-numeric results are null.'}},['input','values','checks']),
    preview_restore:tool('Find a result using only earlier numeric or logical inputs from an attached workbook. Requires formula access. Compare all combinations of up to five changes, keep current formulas, then check candidates in order of fewest edits and distance from the goal. Returns numbers, a proposal and checks for human review. No edits are made.',
      {address,includeCalendar,includeReplacement,goal:{type:'number',description:'Default is the earlier recalculated result.'},
        goalCell:{...address,description:'Use the current visible value of this separate cell as the goal. It must be the same kind of number, date or time. Each proposed edit must keep the goal cell unchanged. Omit goal and calendarGoal.'},
        calendarGoal:text(23,'With includeCalendar, use instead of goal. For dates use YYYY-MM-DD (midnight) with optional HH:MM[:SS] time. For times use elapsed H:MM[:SS].'),
        relation:choice(['equal','at_least','at_most'],'Default equal. Minimum and maximum are inclusive.'),
        tolerance:{type:'number',minimum:0,description:'Absolute tolerance for equal only. Default zero.'},
        allow:list(address,5,'Only these changed inputs may be restored. Omit to consider every changed numeric or logical input.'),
        maxEdits:count(1,5,'Maximum number of inputs to restore. Defaults to five.'),
        requireSaved:{type:'boolean',description:'Require exact matches to the saved Excel result in both files before planning.'},
        includeFormula:{type:'boolean',description:'Permit one formula revision in the comparison. The proposal always keeps the current formula.'}},['address']),
    explain_change:tool('Explain a change in a visible numeric formula or array output across two versions. Requires formula access and an attached baseline. Test every combination of up to five changed inputs in both versions. Verified covers the recalculations. Check savedResults for each original. Only matched is exact. Close is within 1e-9 of the larger magnitude or one, different is outside tolerance and unavailable means no usable cache. Returns addresses, paths, counts and status by default.',
      {address,includeCalendar,includeReplacement,requireSaved:{type:'boolean',description:'Require both original Excel files to have exactly matching numeric saved results for the selected cell. Fail without an explanation if either differs or is unavailable.'},
        includeFormula:{type:'boolean',description:'Optionally include one revised arithmetic, conditional aggregate or lookup formula among the five factors. No expression can be supplied. Formula text is never returned.'},
        includeValues:{type:'boolean',description:'Include results, numeric and logical inputs, Shapley contributions and paired trials. Text and calendar inputs return null with type labels. A set bit in a trial mask selects the current input at that zero-based item position.'}},['address']),
    explain_formula:tool('Explain a visible formula with intermediate values, executed branches and up to 12 direct inputs. Requires formula access. A limited report withholds the steps. Page through the calculation with offset and limit.',
      {address,offset,limit},['address']),
    investigate:tool('Investigate visible workbook errors, direct links and saved Excel differences. Blood chooses the next check. Requires formula access and trace_issues. Additional checks use only granted inspect_spill, check_links and check_excel tools. Returns leads and steps without values or expressions. No edits.',
      {address,sheet,budget:count(1,8,'Maximum number of steps, including unavailable checks. Defaults to 8.'),
        testDates:{type:'boolean',description:`If dates may explain saved differences, allow up to ${agentDateSettings} calendar comparisons on copies. Defaults to off.`}}),
    inspect_spill:tool('Inspect an array, a spill or a #SPILL! address. Locate the intended range, occupied cells, tables, merges and other arrays. Requires formula access. Returns addresses and types without values or expressions. No edits.',{address,limit,offset,suggestSpace:{type:'boolean',description:'Look for nearby empty space for a blocked or off-grid spill on this sheet. A suggestion still needs a worksheet preview.'}},['address']),
    trace_issues:tool('Group visible errors or differences from saved Excel formula results by starting pattern, with paths through recorded reads. Requires formula access. A path is a lead, never proof of cause. Counts cover only the requested scope. No cell values or expressions are returned.',
      {basis:choice(['errors','saved'],'Current calculation errors by default. Use saved for differences from original Excel results.'),
        sheet,start:text(80,'Inspect a group using its first address or a member. Omit address.'),
        address:text(80,'Find every visible start reaching this issue, for example Plan!G5. Omit start.'),
        includeInputs:{type:'boolean',description:'With an errors or saved differences overview only, list up to eight editable numeric inputs read directly by at least two affected formulas including a starting point. Calendar inputs include their type and Excel date system. No values. Do not combine with requireClean.'},
        requireClean:{type:'boolean',description:'Check for zero visible issues. Only for an overview. Do not specify address or start.'},limit,offset}),
    trace:tool('Follow calculated dependencies of one visible cell, or find formulas that read it. Ranges stay compact.',
      {address,direction:choice(['precedents','dependents','error'],'Defaults to precedents.'),
        depth:count(1,4,'Number of levels. Defaults to one.'),limit},['address']),
    check_rounding:tool('Compare rounding every amount with rounding their sum. Use one visible column without a heading or total, or name a table and field. Blank cells are ignored. Non-numbers, suppressed amounts and disagreements fail the check.',
      {range,table:text(255,'One visible table from overview.'),field,
        places:count(0,6,'Decimal places. Defaults to 2.'),
        target:text(80,'Optional recorded total outside the range. It is rounded to the requested places.'),
        basis:choice(['both','lines','once'],'Default both methods must agree. With a target check both, the sum of rounded lines, or the sum rounded once.'),
        showAmounts:{type:'boolean',description:'Include aggregate amounts, the recorded total and lines minus once. Default false.'},offset,limit}),
    check_refresh:tool('Check one linked output against a local Blood refresh without changing it. Give either a table or a query sheet. All sources must be visible, granted workbook cells or generated series. Checks include headers and errors. Returns mismatch addresses only.',
      {table:text(255,'One linked table from overview.'),sheet,offset,limit,
        tolerance:{type:'number',minimum:0,description:'Absolute tolerance for numeric and serial date values. Defaults to exact.'}}),
    check_links:tool('Check visible worksheet formulas for direct external workbook references. One check passes when none remain. Returns cell addresses and counts without source names, values or formula text. Does not read embedded inputs.',
      {sheet,offset,limit}),
    preview_links:tool('On a copy, try embedded XLSX inputs for visible, editable external cell references. Requires a separate saved-input grant. Reports counts, gaps, new errors and agreement with saved results. Never opens a file, fetches data or writes cells. Treat the sources as potentially stale.',
      {sheet}),
    check_excel:tool('Compare current Blood results with saved Excel values on visible cells. Optionally test a date interpretation without changing the workbook.',
      {sheet,dateOrder:choice(['MDY','DMY'],'Temporary month-first or day-first date order.'),
        calendar:choice(calendarLanguages,'Temporary calendar language.'),
        requireMatch:{type:'boolean',description:'Count each visible comparable saved result as a pass or failure under the current settings. Optional suggestions cannot change this verdict.'},
        suggestDates:{type:'boolean',description:`Compare ${agentDateSettings} date settings. Check the suggested setting against how dates were written. Use instead of dateOrder and calendar.`},limit}),
    preview_column:tool('Preview adding one calculated column to a visible Excel table. Requires formula access and empty space on the right. Choose left and either right or value. For round, use left and digits only. The generated formula fills all rows. Returns a proposal for review. No edits are made.',
      {table:text(255,'Name of a visible worksheet table.'),name:text(255,'New, unique heading for the calculated column.'),
        operation:choice(['sum','difference','product','ratio','percent_change','margin','increase_by','decrease_by','days_between','round'],
          'For a = left and b = right or value, choose a+b, a-b, a*b, a/b, (a-b)/b, (a-b)/a, a*(1+b), a*(1-b), end minus start in days or ROUND(a,digits).'),
        left:field,right:field,value:{type:'number',description:'A single number instead of right. For 20 percent use 0.2. Dates need two fields.'},
        digits:count(0,12,'Optional decimal places in ROUND, applied before the display format.'),
        format:choice(['general','number','currency','percent'],'Number display. Defaults to percent for margin and percent_change, otherwise general.'),
        total:choice(['sum','average'],'Optionally calculate this subtotal in the table’s existing totals row.'),watch},
        ['table','name','operation','left']),
    preview_repairs:tool('Preview a repair for up to 12 exceptions found by audit_formulas. Give the same range and direction. Khartoum derives the formula from visible neighbors and returns a proposal for human review. No edits are made.',
      {range,axis,addresses:list(address,12,'Choose addresses with a suggested repair in the scan.'),watch},['range','addresses']),
    preview_inputs:tool('Simulate changes to existing numeric or logical inputs. Date and time edits require calendar and Excel serial days. Return a proposal for human review in Khartoum. No edits are made.',
      {edits:list(shape({address,value:values,calendar},['address','value']),12,'Input addresses and new literal values. Each must keep its type.'),
        watch},['edits','watch']),
    sweep:tool('Compare up to 12 alternative values for one numeric input. Each trial starts from the open workbook.',
      {input:address,values:list({type:'number'},12,'Numeric alternatives, in comparison order.'),watch},['input','values','watch']),
    goal_seek:tool('Use Blood to solve for one numeric input that yields a target formula value. Verify the result and return a proposal for human review.',
      {input:address,output:address,goal:{type:'number',description:'Required numeric result.'},
        watch:list(address,7,'Additional output cells to watch.')},['input','output','goal'])
  };
})();
function agentCheck(schema,value){
  if(schema.anyOf)return schema.anyOf.some(s=>agentCheck(s,value));
  switch(schema.type){
    case 'boolean':return typeof value==='boolean';
    case 'null':return value===null;
    case 'number':return Number.isFinite(value)&&(schema.minimum==null||value>=schema.minimum);
    case 'integer':return Number.isSafeInteger(value)&&value>=schema.minimum&&value<=schema.maximum;
    case 'string':return typeof value==='string'&&(schema.enum?schema.enum.includes(value):
      value.length>=schema.minLength&&value.length<=schema.maxLength);
    case 'array':return Array.isArray(value)&&value.length>=schema.minItems&&value.length<=schema.maxItems&&
      Array.from(value).every(v=>agentCheck(schema.items,v));
    case 'object':return !!value&&typeof value==='object'&&!Array.isArray(value)&&
      [Object.prototype,null].includes(Object.getPrototypeOf(value))&&schema.required.every(k=>Object.hasOwn(value,k))&&
      Object.keys(value).every(k=>Object.hasOwn(schema.properties,k)&&agentCheck(schema.properties[k],value[k]));
    default:return false;
  }
}
