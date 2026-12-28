"use strict";
// Generate M only from validated steps. Never export a stored input program,
// SQL text, file contents, connection strings or executable Excel source.
function mQuoted(value){
  return '"'+String(value).replace(/["#\x00-\x1f]/g,ch=>ch==='"'?'""':ch==='#'?'#(#)':'#('+ch.charCodeAt(0).toString(16).padStart(4,'0')+')')+'"';
}
function mIdentifier(value){return '#'+mQuoted(value)}
function mField(value){return '['+mIdentifier(value)+']'}
function mList(values){return '{'+values.join(', ')+'}'}
function mColumns(names){return mList(names.map(mQuoted))}
function mInverse(map,key){
  const result=[...map].find(([,v])=>v===key);
  queryRequire(result,'This operation cannot be written in the local M subset');
  return result[0];
}
function mLiteral(raw,allowColumn=false){
  if(!raw)return 'null';
  if(raw[0]==='s')return mQuoted(raw.slice(1));
  if(allowColumn&&raw[0]==='c')return mField(raw.slice(1));
  if(raw==='b0'||raw==='b1')return raw==='b0'?'false':'true';
  if(raw[0]==='n'&&Number.isFinite(+raw.slice(1)))return String(+raw.slice(1));
  if(raw[0]==='t'){
    const n=Math.round(Number(raw.slice(1))*86400);
    queryRequire(Number.isFinite(n)&&n>=0&&n<86400);
    return '#time('+[Math.floor(n/3600),Math.floor(n/60)%60,n%60].join(', ')+')';
  }
  if(raw[0]==='d'){
    const serial=Number(raw.slice(1)),date=Codec.SSF.parse_date_code(serial);
    queryRequire(date&&serial>0&&serial!==60,'The date cannot be represented in M');
    return '#date('+[date.y,date.m,date.d].join(', ')+')';
  }
  throw Error('This typed value is unavailable in M.');
}
function mCondition(step){
  const field=mField(step.fields[0]),mode=step.mode,value=mLiteral(step.args?.[0]);
  if(['empty','present'].includes(mode))return field+(mode==='empty'?' = null':' <> null');
  if([...queryModes.values()].includes(mode)){
    queryRequire(!step.ignoreCase,'M export requires case-sensitive comparison');
    return field+' '+mInverse(queryModes,mode)+' '+value;
  }
  const op=new Map([['contains','Text.Contains'],['excludes','Text.Contains'],['begins','Text.StartsWith'],['ends','Text.EndsWith']]);
  return (mode==='excludes'?'not ':'')+queryMapped(op,mode)+'('+field+', '+value+(step.ignoreCase?', Comparer.OrdinalIgnoreCase':'')+')';
}
function mWorksheetExpression(formula,table,currentField,define){
  const text=mapStructured(formula.trim().replace(/^=/,''),item=>{
    const parts=selectorTerms(item.spec);
    if(!item.external&&item.name.toUpperCase()==='DATA'&&parts.length===1&&parts[0].column)
      return 'KhartoumColumn('+mQuoted(parts[0].column)+')';
    queryRequire(!item.external&&(!item.name||item.name.toUpperCase()==='DATA')&&parts.length===2&&parts[0].section==='#THIS ROW'&&parts[1].column,'Use current-row fields in a portable M formula');
    return mField(parts[1].column);
  },plain=>plain.replace(/"(?:[^"]|"")*"/g,str=>mQuoted(str.slice(1,-1).replaceAll('""','"'))));
  const expression=readQueryTokens(queryLex(text));
  function write(node){
    if(node.tag==='field'){
      if(!currentField)return mField(node.name);
      queryRequire(currentField===node.name,'A replacement can use only the original column');
      return '_';
    }
    if(node.tag==='literal')return mLiteral(transformLiteral(node.value));
    if(node.tag==='negative')return '-('+write(node.sub)+')';
    if(node.tag==='name'&&/^(?:true|false)$/i.test(node.name))return node.name.toLowerCase();
    if(node.tag==='binary'&&['+','-','*','/','&','<','<=','>','>=','=','<>'].includes(node.op))return '('+write(node.left)+' '+node.op+' '+write(node.right)+')';
    const fn=queryFnName(node).toUpperCase();
    if(fn==='AND'||fn==='OR'){
      const [left,right]=queryArity(node,2).map(write);return '('+left+' '+fn.toLowerCase()+' '+right+')';
    }
    if(fn==='IFERROR'){
      const [value,otherwise]=queryArity(node,2).map(write);
      return '(try '+value+' otherwise '+otherwise+')';
    }
    if(['ISNUMBER','ISTEXT','ISLOGICAL'].includes(fn))return '('+write(queryArity(node,1)[0])+' is '+fn.slice(2).toLowerCase()+')';
    if(fn==='RANK.EQ'&&define&&!currentField){
      const [field,items,sort]=queryArity(node,2,3);
      const order=sort?queryCount(sort):0;
      queryRequire(queryFnName(items)==='KhartoumColumn'&&queryWord(queryArity(items,1)[0])===queryField(field));
      const arg=write(field);
      const rank=define('(value) => Table.RowCount(Table.SelectRows('+table+', each '+arg+(order?' < ':' > ')+'value)) + 1');
      return rank+'('+arg+')';
    }
    if(['SUM','AVERAGE','MIN','MAX','MEDIAN'].includes(fn)){
      const col=queryArity(node,1)[0];
      queryRequire(queryFnName(col)==='KhartoumColumn'&&!currentField);
      return mInverse(queryReducers,fn.toLowerCase())+'('+table+mField(queryWord(queryArity(col,1)[0]))+')';
    }
    if(fn==='IF'){
      const [condition,yes,no]=queryArity(node,3).map(write);
      return '(if '+condition+' then '+yes+' else '+no+')';
    }
    const list=new Map([['ABS','Number.Abs'],['VALUE','Number.FromText'],['MOD','Number.Mod'],['QUOTIENT','Number.IntegerDivide']]);
    const name=queryMapped(list,fn);
    return name+'('+queryArity(node,fn==='ABS'||fn==='VALUE'?1:2).map(write).join(', ')+')';
  }
  return write(expression);
}
function mQuerySource(input,workbook){
  if(input.kind==='series')return mQuerySeries(input);
  if(input.kind==='connection')return mIdentifier(input.name);
  if(input.kind==='range'){
    const table=tableByName(input.ref.replace(/\[#All\]$/i,''),workbook)?.table;
    const range=workbook.names?.find(n=>n.scope==null&&n.name.toUpperCase()===input.ref.toUpperCase());
    if(table||range){
      const read='Excel.CurrentWorkbook(){[Name='+mQuoted(table?.name||range.name)+']}[Content]';
      return table||input.header===false?read:'Table.PromoteHeaders('+read+', [PromoteAllScalars=true])';
    }
  }
  throw Error('Use an Excel table, a workbook name or a saved connection to export M.');
}
function writeQuery(plan,workbook=book){
  validTransform(plan);
  const statements=[];
  let key='Source',serial=0;
  function next(text){
    do{key='Step'+(++serial)}while(reserved.has(key));
    statements.push('    '+key+' = '+text);
  }
  const reserved=new Set(planSources(plan).map(s=>s.name).filter(Boolean));
  while(reserved.has(key))key+='_';
  statements.push('    '+key+' = '+mQuerySource(plan.source,workbook));
  for(const step of plan.steps){
    const {op,mode,fields=[],args=[],labels=[]}=step;
    const group=mColumns(fields),names=mColumns(labels),first=mQuoted(fields[0]),output=mQuoted(labels[0]);
    const call=(fn,...parts)=>next(fn+'('+[key,...parts].join(', ')+')');
    const second=()=>step.other.kind==='current'?key:mQuerySource(step.other,workbook);
    if(step.ignoreCase&&!['filter','if'].includes(op))throw Error('Clear Ignore case to export this step to M.');
    if([...queryNames.values()].includes(op)){
      call(mInverse(queryNames,op),...(['drop','keep','reorder'].includes(op)?[group]:op==='promote'?['[PromoteAllScalars=true]']:[]));
      continue;
    }
    switch(op){
      case 'duplicate':call('Table.DuplicateColumn',first,output);break;
      case 'date':{
        const [operation,type]=writeDateStep(step);
        if(labels.length)call('Table.AddColumn',output,operation,type);
        else call('Table.TransformColumns',mList([mList([first,operation,type])]));
        break;
      }
      case 'rename':call('Table.RenameColumns',mList(fields.map((name,i)=>mColumns([name,labels[i]]))));break;
      case 'type':call('Table.TransformColumnTypes',mList(fields.map(name=>mList([mQuoted(name),mode==='integer'?'Int64.Type':mode==='currency'?'Currency.Type':'type '+mInverse(queryTypeTags,mode)]))));break;
      case 'text':{
        const operation=mode==='prefix'?'each '+mQuoted(args[0])+' & _':mode==='suffix'?'each _ & '+mQuoted(args[0]):
          ['before','after'].includes(mode)?'each '+mInverse(queryTextOps,mode)+'(_, '+mQuoted(args[0])+')':mInverse(queryTextOps,mode);
        call('Table.TransformColumns',mList(fields.map(name=>mList([mQuoted(name),operation,mode==='length'?'type number':'type text']))));break;
      }
      case 'replace':call('Table.ReplaceValue',mLiteral(args[0]),mLiteral(args[1]),mode==='part'?'Replacer.ReplaceText':'Replacer.ReplaceValue',group);break;
      case 'errors':call('Table.ReplaceErrorValues',mList(fields.map(name=>mList([mQuoted(name),mLiteral(args[0])]))));break;
      case 'fill':call(mode==='up'?'Table.FillUp':'Table.FillDown',group);break;
      case 'filter':call('Table.SelectRows','each '+mCondition(step));break;
      case 'rank':case 'sort':{
        const criteria=mList(fields.map((name,i)=>mList([mQuoted(name),(args[i]||mode)==='desc'?'Order.Descending':'Order.Ascending'])));
        if(op==='rank'){
          const kind=queryMapped(new Map([['competition','Competition'],['ordinal','Ordinal'],['dense','Dense']]),mode);
          call('Table.AddRankColumn',output,criteria,'[RankKind=RankKind.'+kind+']');
        }else call('Table.Sort',criteria);
        break;
      }
      case 'distinct':
        queryRequire(mode!=='last','M export supports keeping the first duplicate');
        call('Table.Distinct',...(fields.length?[group]:[]));break;
      case 'removeErrors':call('Table.RemoveRowsWithErrors',...(fields.length?[group]:[]));break;
      case 'slice':call(mInverse(querySlices,mode),String(step.count||0));break;
      case 'split':{
        queryRequire(['rows','every',undefined,''].includes(mode)&&fields.length===1&&args[0]&&
          [undefined,'raw','csv'].includes(args[1])&&[undefined,'ignore','error'].includes(args[2])&&args.length<=3,
          'Choose each occurrence of a delimiter to export this split');
        const splitter='Splitter.SplitTextByDelimiter('+mQuoted(args[0])+', QuoteStyle.'+(args[1]==='csv'?'Csv':'None')+')';
        if(mode==='rows'){
          const operations=mList([mList([first,splitter,'type {nullable text}'])]);
          next('Table.ExpandListColumn(Table.TransformColumns('+key+', '+operations+'), '+first+')');
        }else{
          queryRequire(labels.length,'Name the output columns for M export');
          call('Table.SplitColumn',first,splitter,names,'null','ExtraValues.'+(args[2]==='ignore'?'Ignore':'Error'));
        }
        break;
      }
      case 'combine':call('Table.CombineColumns',group,'Combiner.CombineTextByDelimiter('+mQuoted(args[0])+', QuoteStyle.None)',output);break;
      case 'extract':{
        queryRequire(['first','last'].includes(mode)&&fields.length===1&&labels.length===1&&
          args.length===2&&args[0]&&['raw','csv'].includes(args[1])&&Number.isInteger(step.count)&&step.count>=0&&step.count<=32767,
          'Use a valid text delimiter and item position');
        const parts='Splitter.SplitTextByDelimiter('+mQuoted(args[0])+', QuoteStyle.'+(args[1]==='csv'?'Csv':'None')+')('+mField(fields[0])+')';
        const select=(mode==='last'?'List.Reverse('+parts+')':parts)+'{'+step.count+'}?';
        call('Table.AddColumn',output,'each '+select,'type nullable text');break;
      }
      case 'cases':{
        queryRequire(args.length>=5&&args.length%4===1&&labels.length===1,'Choose one or more conditions');
        const clauses=[];
        for(let i=0;i<args.length-1;i+=4){
          const [field,mode,value,outcome]=args.slice(i,i+4);
          const condition=mCondition({fields:[field],mode,args:[value],ignoreCase:step.ignoreCase});
          clauses.push('if '+condition+' then '+mLiteral(outcome,true)+' else ');
        }
        call('Table.AddColumn',output,'each '+clauses.join('')+mLiteral(args.at(-1),true));break;
      }
      case 'constant':call('Table.AddColumn',output,'each '+mLiteral(args[0]));break;
      case 'index':call('Table.AddIndexColumn',output,String(step.count||0),String(step.delta??1),'Int64.Type');break;
      case 'formula':{
        if(mode==='update')call('Table.TransformColumns',mList([mList([output,'each '+mWorksheetExpression(args[0],key,labels[0])])]));
        else{
          const expression=mWorksheetExpression(args[0],key,null,text=>{
            let helper;
            do{helper='Helper'+(++serial)}while(reserved.has(helper));
            statements.push('    '+helper+' = '+text);return helper;
          });
          if(mode==='date'||mode==='time'){
            const expr=readQueryTokens(queryLex(expression));
            queryRequire(expr.tag==='binary'&&['+','-'].includes(expr.op)&&expr.right.tag==='literal'&&typeof expr.right.value==='number'&&expr.left.tag==='field','Use a field and a constant duration for date arithmetic');
            const seconds=expr.right.value*86400;
            const duration=Number.isInteger(expr.right.value)?[expr.right.value,0,0,0]:[0,0,0,Math.round(seconds)];
            call('Table.AddColumn',output,'each '+mField(expr.left.name)+' '+expr.op+' #duration('+duration.join(', ')+')','type '+mode);
          }else call('Table.AddColumn',output,'each '+expression);
        }
        break;
      }
      case 'if':call('Table.AddColumn',output,'each if '+mCondition(step)+' then '+mLiteral(args[1],true)+' else '+mLiteral(args[2],true));break;
      case 'group':{
        if(mode==='scalar'){call('Table.RowCount');break}
        const measures=labels.map((label,j)=>{
          const fn=args[2*j],field=mField(args[2*j+1]);
          const expr=fn==='rows'?'Table.RowCount(_)':fn==='unique'?'List.NonNullCount(List.Distinct('+field+'))':mInverse(queryReducers,fn)+'('+field+')';
          return mList([mQuoted(label),'each '+expr]);
        });
        call('Table.Group',group,mList(measures),...(mode==='local'?['GroupKind.Local']:[]));break;
      }
      case 'pivot':call('Table.Pivot',labels.length?names:'List.Distinct(Table.Column('+key+', '+first+'))',
        first,mQuoted(fields[1]),...(mode==='single'?[]:[mInverse(queryReducers,mode)]));break;
      case 'unpivot':call(mode==='others'?'Table.UnpivotOtherColumns':'Table.Unpivot',group,output,mQuoted(labels[1]));break;
      case 'append':next('Table.Combine('+mList([key,mQuerySource(step.other,workbook)])+')');break;
      case 'parameter':{
        queryRequire(Number.isInteger(step.count)&&step.count>=0&&step.count<50000&&args.length,'Choose a parameter row and column');
        call('Table.SelectRows','each '+mField(fields[0])+' '+mInverse(queryModes,mode)+' '+second()+'{'+step.count+'}'+mField(args[0]));
        break;
      }
      case 'cross':{
        queryRequire(labels.length&&args.length===1,'Choose the columns to expand in the cross join');
        const joined=mQuoted('Khartoum pairs '+(serial+1));
        call('Table.AddColumn',joined,'each '+second());
        call('Table.ExpandTableColumn',joined,names,mColumns(labels.map(name=>args[0]+name)));
        break;
      }
      case 'joinFlat':call('Table.Join',group,second(),mColumns(args.slice(1)),mInverse(queryJoinKinds,mode));break;
      case 'joinSummary':{
        const joinName=mQuoted('Khartoum join '+(serial+1)),base=fields.length+1;
        call('Table.NestedJoin',group,second(),mColumns(args.slice(1,base)),joinName,mInverse(queryJoinKinds,mode));
        const measures=labels.map((label,i)=>{
          const op=args[base+i*2],column=args[base+i*2+1]||(op==='rows'?args[1]:'');
          return mList([mQuoted(column),mInverse(queryReducers,op),mQuoted(label)]);
        });
        call('Table.AggregateTableColumn',joinName,mList(measures));break;
      }
      case 'join':{
        if(!labels.length&&/Anti|Semi/.test(mode)){
          call('Table.Join',group,second(),mColumns(args.slice(1)),mInverse(queryJoinKinds,mode));break;
        }
        queryRequire(labels.length&&!mode.endsWith('Semi'),'Choose the fields to expand after the join');
        const joinName=mQuoted('Khartoum join '+(serial+1));
        call('Table.NestedJoin',group,second(),mColumns(args.slice(1)),joinName,mInverse(queryJoinKinds,mode));
        call('Table.ExpandTableColumn',joinName,names,mColumns(labels.map(name=>args[0]+name)));break;
      }
      default:throw Error('M export is unavailable for '+transformActions[op]+'.');
    }
  }
  return 'let\n'+statements.join(',\n')+'\nin\n    '+key;
}
