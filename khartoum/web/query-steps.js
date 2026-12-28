"use strict";
// Import only expressions that can be represented by repeatable typed
// worksheet steps. No connector, user-defined function or expression is run.
const queryModes=new Map([['=','eq'],['<>','ne'],['>','gt'],['>=','ge'],['<','lt'],['<=','le']]);
const queryFnName=node=>node?.tag==='call'&&node.fn.tag==='name'?node.fn.name:'';
const queryNames=new Map([['Table.RemoveColumns','drop'],['Table.SelectColumns','keep'],['Table.ReorderColumns','reorder'],
  ['Table.ReverseRows','reverse'],['Table.PromoteHeaders','promote'],['Table.DemoteHeaders','demote'],['Table.Transpose','transpose']]);
const queryTextOps=new Map([['Text.Trim','trim'],['Text.Clean','clean'],['Text.Upper','upper'],['Text.Lower','lower'],
  ['Text.Proper','proper'],['Text.Length','length'],['Text.BeforeDelimiter','before'],['Text.AfterDelimiter','after']]);
const querySlices=new Map([['Table.FirstN','top'],['Table.LastN','bottom'],['Table.Skip','skip'],['Table.RemoveLastN','drop']]);
const queryReducers=new Map([['List.Sum','sum'],['List.Average','average'],['List.Min','min'],['List.Max','max'],['List.Median','median'],
  ['List.StandardDeviation','stddev'],['List.NonNullCount','count'],['List.First','first'],['List.Last','last'],['List.Count','rows']]);
const queryTypeTags=new Map([['text','text'],['number','number'],['date','date'],['time','time'],['logical','logical'],['Int64.Type','integer'],['Int32.Type','integer'],['Decimal.Type','number'],['Number.Type','number'],
  ['datetime','datetime'],['any','any'],['Currency.Type','currency']]);
const queryJoinKinds=new Map([['JoinKind.LeftOuter','left'],['JoinKind.RightOuter','right'],['JoinKind.FullOuter','full'],['JoinKind.Inner','inner'],
  ['JoinKind.LeftAnti','leftAnti'],['JoinKind.RightAnti','rightAnti'],['JoinKind.LeftSemi','leftSemi'],['JoinKind.RightSemi','rightSemi']]);
function queryJoinKind(kind){
  if(kind.tag==='literal'){
    const modes=['inner','left','right','full','leftAnti','rightAnti','leftSemi','rightSemi'];
    const k=queryCount(kind);queryRequire(k>=0&&k<modes.length,'Unknown join kind');return modes[k];
  }
  return queryMapped(queryJoinKinds,querySymbol(kind));
}
function queryJoinSummary(node,join){
  const [,column,measures]=queryArity(node,3);
  queryRequire(join&&join.name===queryWord(column),'Only a nested join can be summarized');
  const {fields,match,mode,other}=join;
  queryRequire(mode==='left'||mode==='inner','Use a left or inner join for grouped values');
  const args=['',...match],labels=[];
  for(const parts of queryEntries(measures)){
    queryRequire(parts.length===3,'Choose a source column, aggregate and output label');
    args.push(queryMapped(queryReducers,querySymbol(parts[1])),queryWord(parts[0]));
    labels.push(queryWord(parts[2]));
  }
  queryRequire(labels.length&&labels.length<=32,'Use 1–32 measures');
  return {op:'joinSummary',mode,fields,args,labels,other};
}
function queryRequire(test,reason='Unsupported M expression'){
  if(!test)throw Error(reason+'.');
}
function queryArity(node,min,max=min){
  queryRequire(node?.tag==='call'&&node.args.length>=min&&node.args.length<=max,'Unsupported arguments for '+(queryFnName(node)||'M function'));
  return node.args;
}
function queryWord(node){
  queryRequire(node?.tag==='literal'&&typeof node.value==='string','Use literal column names or text');return node.value;
}
function queryCount(node){
  queryRequire(node?.tag==='literal'&&Number.isSafeInteger(node.value),'Use an integer');return node.value;
}
function queryList(node){
  queryRequire(node?.tag==='list','Expected a list');return node.items;
}
function queryStrings(node){return node?.tag==='literal'?[queryWord(node)]:queryList(node).map(queryWord)}
function queryField(node){queryRequire(node?.tag==='field','Expected a row field');return node.name}
function queryEach(node){queryRequire(node?.tag==='each','Expected each followed by a row expression');return node.expr}
function querySymbol(node){queryRequire(node?.tag==='name'||node?.tag==='type','Use a built-in M identifier');return node.name}
function queryMapped(map,key){
  queryRequire(map.has(key),'Unsupported M operation '+String(key).slice(0,90));return map.get(key);
}
function queryEntries(node){
  const list=queryList(node);
  return list[0]?.tag==='literal'?[list]:list.map(queryList);
}
function queryValue(node,allowField=false){
  if(node?.tag==='literal')return transformLiteral(node.value);
  if(allowField&&node?.tag==='field')return 'c'+node.name;
  if(queryFnName(node)==='#time'){
    const [h,m,s]=queryArity(node,3).map(queryCount);
    queryRequire(h>=0&&h<24&&m>=0&&m<60&&s>=0&&s<60,'Use a valid clock time');
    return 't'+(h*3600+m*60+s)/86400;
  }
  if(queryFnName(node)==='#date'){
    const [y,m,d]=queryArity(node,3).map(queryCount);
    const serial=excelDate(y+'-'+m+'-'+d,false);
    queryRequire(Number.isInteger(serial)&&serial>0&&serial!==60&&serial<=2958465,'Use an Excel date');
    return 'd'+serial;
  }
  throw Error('Expected a literal, date or result field.');
}
function queryCondition(expr){
  if(expr.tag==='binary'&&queryModes.has(expr.op)){
    const key=queryField(expr.left),raw=queryValue(expr.right);
    return {fields:[key],mode:queryModes.get(expr.op),args:[raw]};
  }
  const fn=queryFnName(expr),mode=new Map([['Text.Contains','contains'],['Text.StartsWith','begins'],['Text.EndsWith','ends']]);
  if(expr.tag==='not'&&queryFnName(expr.sub)==='Text.Contains')return {...queryCondition(expr.sub),mode:'excludes'};
  if(mode.has(fn)){
    const [field,value,caseMode]=queryArity(expr,2,3);
    const caseName=caseMode&&querySymbol(caseMode);
    queryRequire(!caseMode||['Comparer.OrdinalIgnoreCase','Comparer.Ordinal'].includes(caseName),'Use an ordinal comparer');
    return {fields:[queryField(field)],mode:mode.get(fn),args:['s'+queryWord(value)],ignoreCase:caseName==='Comparer.OrdinalIgnoreCase'};
  }
  if(expr.tag==='field')return {fields:[expr.name],mode:'eq',args:['b1']};
  throw Error('This row condition needs the full M engine.');
}
function queryScalar(node,depth=0,currentField){
  queryRequire(depth<48,'Use a shorter calculated column');
  const emit=n=>queryScalar(n,depth+1,currentField);
  if(node.tag==='name'&&node.name==='_'&&currentField)return rowHeading(currentField);
  if(node.tag==='rank')return 'RANK.EQ('+rowHeading(node.field)+',Data['+escapeHeading(node.field)+'],'+node.order+')';
  if(node.tag==='aggregate')return node.fn+'(Data['+escapeHeading(node.field)+'])';
  if(node.tag==='try')return 'IFERROR('+emit(node.expr)+','+emit(node.fallback)+')';
  if(node.tag==='binary'&&node.op==='is'){
    const name=queryMapped(new Map([['number','ISNUMBER'],['logical','ISLOGICAL'],['text','ISTEXT']]),querySymbol(node.right));
    return name+'('+emit(node.left)+')';
  }
  if(node.tag==='field')return rowHeading(node.name);
  if(node.tag==='literal'){
    if(typeof node.value==='number')return String(node.value);
    if(typeof node.value==='boolean')return node.value?'TRUE':'FALSE';
    if(typeof node.value==='string')return '"'+node.value.replaceAll('"','""')+'"';
  }
  if(node.tag==='binary'&&['and','or'].includes(node.op))return node.op.toUpperCase()+'('+emit(node.left)+','+emit(node.right)+')';
  if(node.tag==='negative')return '-('+emit(node.sub)+')';
  if(node.tag==='binary'&&['=','<>'].includes(node.op)&&node.right.tag==='literal'&&typeof node.right.value==='number')return '('+emit(node.left)+node.op+emit(node.right)+')';
  if(node.tag==='binary'&&['+','-','*','/','&','>','>=','<','<='].includes(node.op))return '('+emit(node.left)+node.op+emit(node.right)+')';
  if(node.tag==='if')return 'IF('+[node.test,node.yes,node.no].map(emit).join(',')+')';
  const fn=queryFnName(node);
  if(fn==='#duration'){
    const [d,h,m,s]=queryArity(node,4).map(queryCount);
    const serial=d+h/24+m/1440+s/86400;
    queryRequire(Number.isFinite(serial));
    return String(serial);
  }
  if(fn==='Number.Mod'||fn==='Number.IntegerDivide')return (fn==='Number.Mod'?'MOD':'QUOTIENT')+'('+queryArity(node,2).map(emit).join(',')+')';
  if(fn==='Number.Abs')return 'ABS('+emit(queryArity(node,1)[0])+')';
  if(fn==='Number.FromText')return 'VALUE('+emit(queryArity(node,1)[0])+')';
  throw Error('The calculated column uses an unsupported M function or value.');
}
function queryGroup(node){
  const [,key,aggregates,kind]=queryArity(node,3,4);
  const step={op:'group',fields:queryStrings(key),args:[],labels:[]};
  if(kind)step.mode=queryMapped(new Map([['GroupKind.Local','local'],['GroupKind.Global','global']]),querySymbol(kind));
  for(const parts of queryEntries(aggregates)){
    queryRequire(parts.length===2||parts.length===3,'Invalid aggregation');
    const expr=queryEach(parts[1]),fn=queryFnName(expr);
    step.labels.push(queryWord(parts[0]));
    const input=queryArity(expr,1)[0];
    if(fn==='Table.RowCount'&&querySymbol(input)==='_')step.args.push('rows','');
    else if(fn==='List.NonNullCount'&&queryFnName(input)==='List.Distinct')step.args.push('unique',queryField(queryArity(input,1)[0]));
    else step.args.push(queryMapped(queryReducers,fn),queryField(input));
  }
  return step;
}
function queryPivot(node){
  const [source,labels,attr,values,aggregator]=queryArity(node,4,5);
  const field=queryWord(attr),step={op:'pivot',mode:aggregator?queryMapped(queryReducers,querySymbol(aggregator)):'single',fields:[field,queryWord(values)]};
  if(labels.tag==='list')step.labels=queryStrings(labels);
  else{
    queryRequire(queryFnName(labels)==='List.Distinct'&&source.tag==='name','Use a list of pivot headings');
    const column=queryArity(labels,1)[0];
    if(column.tag==='select')queryRequire(querySymbol(column.object)===source.name&&column.name===field);
    else {
      queryRequire(queryFnName(column)==='Table.Column');
      const [table,name]=queryArity(column,2);queryRequire(querySymbol(table)===source.name&&queryWord(name)===field);
    }
  }
  return step;
}
function queryColumnTransforms(node){
  const steps=[],typed=queryFnName(node)==='Table.TransformColumnTypes';
  const [,operations,culture]=queryArity(node,2,typed?3:2);
  if(culture)queryRequire(queryWord(culture)==='en-US','Only the default or en-US conversion culture is supported');
  for(const parts of queryEntries(operations)){
    queryRequire(parts.length===2||(!typed&&parts.length===3),'Invalid column transform');
    const name=queryWord(parts[0]),op=parts[1];
    const calendar=!typed&&queryDateOperation(op.tag==='each'?op.expr:op,null,name);
    if(calendar){steps.push(calendar);continue}
    let step;
    if(typed)step={op:'type',mode:queryMapped(queryTypeTags,querySymbol(op))};
    else if(op.tag==='each'){
      const expr=op.expr;
      if(expr.tag==='binary'&&expr.op==='&'){
        const prefix=expr.left.tag==='literal';
        queryRequire(querySymbol(prefix?expr.right:expr.left)==='_');
        step={op:'text',mode:prefix?'prefix':'suffix',args:[queryWord(prefix?expr.left:expr.right)]};
      }else if(!queryTextOps.has(queryFnName(expr))){
        steps.push({op:'formula',mode:'update',labels:[name],fields:queryNullInputs(expr,name),args:['='+queryScalar(expr,0,name)]});continue;
      }else{
        const mode=queryMapped(queryTextOps,queryFnName(expr)),delimiter=mode==='before'||mode==='after';
        const [raw,extra]=queryArity(expr,delimiter?2:1);
        queryRequire(querySymbol(raw)==='_');step={op:'text',mode,...delimiter?{args:[queryWord(extra)]}:{}};
      }
    }else step={op:'text',mode:queryMapped(queryTextOps,querySymbol(op))};
    const last=steps.at(-1);
    if(last&&last.op===step.op&&last.mode===step.mode&&!last.args&&!step.args&&!last.fields.includes(name))last.fields.push(name);
    else steps.push({...step,fields:[name]});
  }
  return steps;
}

function queryNullInputs(node,current){
  const required=new Set();
  function visit(expr){
    if(expr.tag==='field')required.add(expr.name);
    if(expr.tag==='name'&&expr.name==='_'&&current)required.add(current);
    if(expr.tag==='negative')visit(expr.sub);
    if(expr.tag==='binary'&&['+','-','*','/','&'].includes(expr.op)){visit(expr.left);visit(expr.right)}
    if(expr.tag==='call'&&['Number.Abs','Number.FromText','Number.Mod','Number.IntegerDivide'].includes(queryFnName(expr)))expr.args.forEach(visit);
  }
  visit(node);return [...required];
}

// Preserve the order and typed outcomes of an M if / else if chain.
// Worksheet IF would change the semantics of text equality and nulls.
function queryCases(expr,labels){
  const conditions=[],args=[],fields=new Set(),sensitivity=new Set();
  let node=expr;
  while(node.tag==='if'){
    queryRequire(conditions.length<64,'Use up to 64 conditions');
    const test=queryCondition(node.test),field=test.fields[0],value=queryValue(node.yes,true);
    if(['contains','excludes','begins','ends'].includes(test.mode))sensitivity.add(!!test.ignoreCase);
    else if(test.args[0]?.startsWith('s'))sensitivity.add(false);
    fields.add(field);
    args.push(field,test.mode,test.args[0],value);
    conditions.push(test);node=node.no;
  }
  queryRequire(sensitivity.size<=1,'Choose the same case sensitivity for each condition');
  const fallback=queryValue(node,true);
  if(conditions.length===1)return {op:'if',labels,...conditions[0],args:[...args.slice(2),fallback]};
  return {op:'cases',fields:[...fields],labels,args:[...args,fallback],ignoreCase:sensitivity.has(true)};
}
