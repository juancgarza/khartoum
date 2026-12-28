'use strict';
// Accept the explicit scalar splitter that Excel emits. A list produced
// by any other M program is outside this transform.
function querySplitArgs(splitter,overflow){
  queryRequire(queryFnName(splitter)==='Splitter.SplitTextByDelimiter','Use Splitter.SplitTextByDelimiter');
  const [separator,quote,csvStyle]=queryArity(splitter,1,3);
  const optional=node=>!node||node.tag==='literal'&&node.value===null;
  const style=optional(quote)?'raw':queryMapped(new Map([['QuoteStyle.None','raw'],['QuoteStyle.Csv','csv']]),querySymbol(quote));
  if(!optional(csvStyle))queryRequire(querySymbol(csvStyle)==='CsvStyle.QuoteAfterDelimiter','Choose quotes immediately after delimiters');
  const delimiter=queryWord(separator);
  queryRequire(delimiter&&(!delimiter.includes('"')||style!=='csv'),'Choose a nonempty separator without CSV quotes');
  return overflow?[delimiter,style,overflow]:[delimiter,style];
}
function querySplitColumns(node){
  const [,column,splitter,names,missing,option]=queryArity(node,3,6);
  const field=queryWord(column);
  queryRequire(!missing||missing.tag==='literal'&&missing.value===null,'Use null for missing pieces');
  let labels=[];
  if(names?.tag==='literal'&&typeof names.value==='number'){
    const n=queryCount(names);
    queryRequire(n>=1&&n<=256,'Split into one to 256 columns');
    labels=Array.from({length:n},(_,i)=>field+'.'+(i+1));
  }else if(names&&!(names.tag==='literal'&&names.value===null))labels=queryStrings(names);
  const overflow=option?queryMapped(new Map([['ExtraValues.Ignore','ignore'],['ExtraValues.Error','error']]),querySymbol(option)):'ignore';
  return {op:'split',mode:'every',fields:[field],args:querySplitArgs(splitter,overflow),labels};
}
function querySplitListType(node){
  if(!node)return true;
  const text=item=>item?.tag==='type'&&item.name==='text';
  if(node.tag==='listType')return text(node.item);
  if(node.tag!=='let'||node.assignments.length!==1||node.result.tag!=='listType')return false;
  const {name,node:binding}=node.assignments[0];
  if(node.result.item?.tag!=='name'||node.result.item.name!==name)return false;
  if(text(binding))return true;
  const meta=binding.meta;
  return binding.tag==='meta'&&text(binding.base)&&meta.tag==='record'&&meta.fields.length===1&&
    meta.fields[0][0]==='Serialized.Text'&&meta.fields[0][1].tag==='literal'&&meta.fields[0][1].value===true;
}
function querySplitRows(node,env){
  const [input,column]=queryArity(node,2);
  const field=queryWord(column);
  let change=input;
  for(let n=0;n<64&&change.tag==='name'&&env.has(change.name);n++)change=env.get(change.name);
  queryRequire(queryFnName(change)==='Table.TransformColumns','Expand a delimited text list');
  const [source,operations]=queryArity(change,2);
  const entries=queryEntries(operations);
  queryRequire(entries.length===1&&[2,3].includes(entries[0].length),'Split just the expanded column');
  const [name,splitter,type]=entries[0];
  queryRequire(queryWord(name)===field&&querySplitListType(type),'Expand the same column as a list of text');
  let args;
  if(splitter.tag==='each'&&queryFnName(splitter.expr)==='Text.Split'){
    const [value,separator]=queryArity(splitter.expr,2);
    queryRequire(value.tag==='name'&&value.name==='_'&&queryWord(separator));
    args=[separator.value,'raw'];
  }else args=querySplitArgs(splitter);
  return {source,step:{op:'split',mode:'rows',fields:[field],args}};
}

function querySplitItem(expr,title){
  // Excel often binds the split list in an inner let and uses item
  // access with a trailing question mark to return null if it is short.
  const inner=expr.tag==='let'?expr.result:expr;
  if(inner.tag!=='optional'||inner.item.tag!=='lookup')return;
  const lookup=inner.item;
  let list=lookup.object;
  if(expr.tag==='let'){
    queryRequire(expr.assignments.length===1&&list.tag==='name'&&list.name===expr.assignments[0].name,
      'Use one named list of text for extraction');
    list=expr.assignments[0].node;
  }
  const reverse=queryFnName(list)==='List.Reverse';
  if(reverse)[list]=queryArity(list,1);
  let field,args;
  if(queryFnName(list)==='Text.Split'){
    const [input,separator]=queryArity(list,2);
    field=queryField(input);args=[queryWord(separator),'raw'];
  }else{
    field=queryField(queryArity(list,1)[0]);
    args=querySplitArgs(list.fn);
  }
  const count=queryCount(lookup.key);
  queryRequire(count>=0&&count<=32767&&args[0],'Choose a nonnegative split index and a delimiter');
  return {op:'extract',mode:reverse?'last':'first',fields:[field],args,labels:[title],count};
}
