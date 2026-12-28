'use strict';
// An ellipsis in the reference index may stand for one optional input,
// repeated inputs or a series of pairs. Keep the picker, in-cell hints
// and guided fields on the same signature.
function completeArgumentNames(index){
  const tails={
    CELL:['[reference]','Cell to inspect.'],COLUMN:['[reference]','A reference, or leave empty for this column.'],
    DATE:['day','Day of the month.'],DROP:['[columns]','Columns to drop. Negative counts start at the end.'],
    EDATE:['months','Shift forward or backward by this many months.'],EOMONTH:['months','Month offset before moving to the last day.'],
    EXPAND:['[pad_with]','Value to fill the new cells.'],FILTER:['[if_empty]','Return this value if no rows match.'],
    'GAMMALN.PRECISE':['x','A positive number.'],INDIRECT:['[a1]','TRUE for A1 references or FALSE for R1C1.'],
    IRR:['[guess]','Starting estimate for the return.'],LOG:['[base]','Defaults to 10.'],
    LOOKUP:['[result_vector]','Matching result range for a vector lookup.'],N:['value','Value to turn into a number.'],
    NUMBERVALUE:['[group_separator]','Character used between groups of digits.'],
    OFFSET:['[width]','Number of columns in the returned reference.'],
    RANDARRAY:['[whole_number]','TRUE for integers, FALSE for decimals.'],
    REDUCE:['function','A LAMBDA of two arguments or a function name.'],REGEXEXTRACT:['[case_sensitivity]','0 for case-sensitive, 1 to ignore case.'],
    RIGHT:['[num_chars]','Number of characters to return. Defaults to one.'],ROMAN:['[form]','0 for classic notation, 1 through 4 for shorter forms.'],
    SCAN:['function','A LAMBDA of two arguments or a function name.'],SEARCH:['[start_num]','Start at this character, counting from 1.'],
    SEQUENCE:['[step]','Change per value. Defaults to 1.'],SHEET:['[value]','Sheet name, defined name or reference.'],
    SHEETS:['[reference]','Count the sheets in a reference.'],SORT:['[by_col]','TRUE sorts columns. The default sorts rows.'],
    TAKE:['[columns]','Columns to return. Negative counts start at the end.'],TEXTSPLIT:['[pad_with]','Value to fill shorter rows.'],
    TOCOL:['[scan_by_column]','TRUE reads down each column first.'],TOROW:['[scan_by_column]','TRUE reads down each column first.'],
    TRIMRANGE:['[trim_columns]','0 keeps columns, 1 trims leading, 2 trailing, 3 both.'],
    UNIQUE:['[exactly_once]','TRUE returns only items that occur once.'],WRAPCOLS:['[pad_with]','Fill the last column with this value.'],
    WRAPROWS:['[pad_with]','Fill the last row with this value.']
  };
  for(const [name,tail] of Object.entries(tails)){
    const args=index[name][1];
    if(args.at(-1)?.[0]==='…')args.splice(-1,1,tail);
  }
  for(const name of ['TEXTBEFORE','TEXTAFTER']){
    index[name][1][1][1]='One separator, a range of alternatives or an array such as {",","-"}.';
    index[name][1][2][1]='Which match to use. Enter -1 to find the last match.';
  }
  index.TEXTSPLIT[1][1][1]='Column separators as text, a range or an array such as {",","-"}. Leave empty to split into rows only.';
  index.TEXTSPLIT[1][2][1]='One or more row separators. Leave empty for a single row.';
  const fixed={
    DATE:'year month day',LEFT:'text [num_chars]',FIND:'find_text within_text [start_num]',OFFSET:'reference rows cols [height] [width]',
    LOOKUP:'lookup_value lookup_vector [result_vector]',VLOOKUP:'lookup_value table_array column_index_num [range_lookup]',
    HLOOKUP:'lookup_value table_array row_index [range_lookup]',MATCH:'lookup_value lookup_array [match_type]',
    TEXTJOIN:'delimiter ignore_empty text1 …',NPV:'rate value1 …',RANDARRAY:'[rows] [columns] [min] [max] [whole_number]'
  };
  for(const [name,args] of Object.entries(fixed))for(const [i,key] of args.split(' ').entries())index[name][1][i][0]=key;
  for(const name of ['SUMIFS','COUNTIFS','AVERAGEIFS','MAXIFS','MINIFS']){
    const args=index[name][1],start=Number(name!=='COUNTIFS');
    if(start)args[0][0]=name.slice(0,-3).toLowerCase()+'_range';
    args.splice(start,args.length,['criteria_range1','Cells to test against the first condition.'],
      ['criteria1','A value, expression or condition such as ">0".'],['[criteria_range2]','Another range to test.'],
      ['[criteria2]','Condition for the second range.'],['…','']);
  }
  index.LET[1]=[['name1','A local name.'],['value1','Value bound to the name.'],['…',''],['calculation','Final expression using these names.']];
  index.MAP[1]=[['array1','Input values.'],['…',''],['function','One parameter for each array, or a function name.']];
  index.SORTBY[1]=[['array','Cells to sort.'],['by_array1','Sort using these values.'],['[sort_order1]','1 ascending or -1 descending.'],['…','']];
}
// Offsets in the localized editor are UTF-16 indices. Punctuation inside
// quoted text, structured references, unions and arrays stays in its field.
function functionFrames(text,separator=formulaSeparator()){
  const calls=[],stack=[];
  const lex=/"(?:[^"]|"")*(?:"|$)|'(?:[^']|'')*(?:'|$)|([\p{L}_\\][\p{L}\p{M}\p{N}_.\\]*)\s*\(|[(){},;]/gu;
  for(const m of maskedTables(text,true).matchAll(lex)){
    const [token,word]=m;
    if(token.startsWith('"')||token.startsWith("'"))continue;
    if(token==='('||word||token==='{'){
      const frame={start:m.index,open:m.index+token.length-1,name:word?.toUpperCase(),commas:[],end:text.length};
      if(word)calls.push(frame);
      stack.push(frame);
    }else if(token===')'||token==='}'){
      const frame=stack.pop();
      if(frame){frame.close=m.index;frame.end=m.index+1}
    }else if(token===separator&&stack.length)stack.at(-1).commas.push(m.index);
  }
  return calls;
}
function frameArguments(text,frame){
  const result=[];
  let start=frame.open+1;
  for(const stop of [...frame.commas,frame.close??text.length]){
    result.push(text.slice(start,stop));start=stop+1;
  }
  return result.length===1&&!result[0].trim()?[]:result;
}
function functionNamed(name,i=book.index){
  const key=standardFunctionName(name);
  return functionCatalog(i).find(item=>item.name===(item.definition?name:key)&&implemented(item));
}
function functionAt(text,cursor,i=book.index,afterName=false){
  if(!text.startsWith('='))return;
  const frames=functionFrames(text);
  const call=frames.reverse().find(f=>cursor>=f.start&&cursor<=f.end&&
    (!afterName||cursor===f.open||cursor===f.open+1));
  if(call&&(!afterName||cursor<=call.open+1)){
    const item=functionNamed(call.name,i);
    if(item)return {...call,item,args:frameArguments(text,call),active:call.commas.filter(pos=>pos<cursor).length};
  }
  // A function name can be complete before the opening parenthesis exists.
  const before=text.slice(0,cursor),word=/([\p{L}_\\][\p{L}\p{M}\p{N}_.\\]*)$/u.exec(before);
  if(!word||/^[\p{L}\p{M}\p{N}_.\\]/u.test(text.slice(cursor)))return;
  const probe=functionFrames(before+'(').at(-1);
  if(!probe||probe.open!==cursor||probe.start!==word.index)return;
  const item=functionNamed(probe.name,i);
  if(item)return {...probe,item,args:[],end:cursor,active:0};
}
function inputDefinition(item,count){
  const name=item.name,labels=item.args.filter(([n])=>n!=='…');
  let multiple=item.args.some(([n])=>n.includes('…')),tail=0,group=1;
  if(['LET','MAP','LAMBDA'].includes(name)){
    tail=1;multiple=true;if(name==='LET')group=2;
  }else if(['IFS','SWITCH'].includes(name)){
    labels.splice(name==='IFS'?2:3,1);
    group=2;multiple=true;
    if(name==='SWITCH')tail=1;
  }else if(['SUMIFS','COUNTIFS','MAXIFS','MINIFS','AVERAGEIFS','SORTBY'].includes(name)){
    group=2;multiple=true;
    if(name!=='SORTBY')labels.splice(-2);
  }
  if(['RTD','CONCATENATE','GETPIVOTDATA','CUBEVALUE'].includes(name))multiple=true;
  if(name==='GETPIVOTDATA')group=2;
  if(name==='SWITCH'&&count>=3&&count%2)count++;
  if(name==='LAMBDA'&&count===1)labels.shift();
  const size=Math.max(count||0,labels.length);
  const inputs=[];
  for(let i=0;i<size;i++){
    const offset=labels.length-tail;
    let label;
    if(i<offset)label=labels[i];
    else if(tail&&i===size-1)label=labels.at(-1);
    else if(multiple&&offset>=group){
      const n=offset-group+(i-offset)%group;
      const [key,help]=labels[n];
      const stem=key.replace(/[\[\]…]/g,'').split(',')[0].replace(/\d+$/,'');
      const num=(Number(key.match(/\d+/)?.[0])||1)+1+Math.floor((i-offset)/group);
      label=['['+stem+num+']',help];
    }
    const [key,help]=label||['argument'+(i+1),''];
    inputs.push({name:key.replace(/[\[\]…]/g,'').split(',')[0].trim(),optional:key.startsWith('['),help});
  }
  return {inputs,multiple,tail,group};
}

// While editing a nested call its surrounding expression may still be
// incomplete. Recreate only the LET bindings visible at this position.
function inFunctionScope(before,value){
  if(!/\bLET\s*\(/i.test(before)||!value)return value;
  const frames=functionFrames(before);
  for(const f of frames.reverse()){
    if(f.name!=='LET'||f.close!=null)continue;
    const pairs=f.commas.length-f.commas.length%2;
    if(pairs)value='LET('+before.slice(f.open+1,f.commas[pairs-1]+1)+value+')';
  }
  return value;
}
function argumentPreviewInputs(ctx,item,{body,args}){
  const outer=(ctx.parent||'')+ctx.left;
  const scoped=part=>inFunctionScope(outer,part);
  const values=args.map((arg,j)=>{
    if(item.name==='LAMBDA'||!arg.trim())return '';
    if(item.name==='LET'){
      if(j<args.length-1&&j%2===0)return '';
      const n=j-j%2;
      if(n)arg='LET('+args.slice(0,n).join(formulaSeparator())+formulaSeparator()+arg+')';
    }
    return scoped(arg);
  });
  return {formula:'='+scoped(body),values};
}
