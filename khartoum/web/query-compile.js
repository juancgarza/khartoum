"use strict";
function queryOperation(node,plan,env,aliases,parameter){
  const fn=queryFnName(node);
  if(queryNames.has(fn)){
    const op=queryNames.get(fn);
    if(['keep','drop','reorder'].includes(op))return [{op,fields:queryStrings(queryArity(node,2)[1])}];
    const [,record]=queryArity(node,1,op==='promote'?2:1);
    if(record)queryRequire(record.tag==='record'&&record.fields.length===1&&record.fields[0][0]==='PromoteAllScalars'&&record.fields[0][1].value===true);
    return [{op}];
  }
  if(querySlices.has(fn)){
    const [,n]=queryArity(node,1,2);return [{op:'slice',mode:querySlices.get(fn),count:n?queryCount(n):1}];
  }
  switch(fn){
    case 'Table.RenameColumns':{
      const pairs=queryEntries(queryArity(node,2)[1]);
      queryRequire(pairs.every(row=>row.length===2));
      return [{op:'rename',fields:pairs.map(row=>queryWord(row[0])),labels:pairs.map(row=>queryWord(row[1]))}];
    }
    case 'Table.RemoveRowsWithErrors':
    case 'Table.Distinct':{
      const [,fields]=queryArity(node,1,2);
      return [{op:fn==='Table.Distinct'?'distinct':'removeErrors',fields:fields?queryStrings(fields):[]}];
    }
    case 'Table.TransformColumnTypes':case 'Table.TransformColumns':return queryColumnTransforms(node);
    case 'Table.FillUp':case 'Table.FillDown':
      return [{op:'fill',mode:fn==='Table.FillUp'?'up':'down',fields:queryStrings(queryArity(node,2)[1])}];
    case 'Table.SelectRows':{
      const predicate=queryEach(queryArity(node,2)[1]);
      const steps=[];
      function push(expr){
        if(expr.tag==='binary'&&expr.op==='and'){push(expr.left);push(expr.right)}
        else steps.push(parameter?.(expr)||{op:'filter',...queryCondition(expr)});
      }
      push(predicate);return steps;
    }
    case 'Table.AddRankColumn':{
      const [source,title,criteria,opts]=queryArity(node,3,4);
      const sort=queryOperation({tag:'call',fn:{tag:'name',name:'Table.Sort'},args:[source,criteria]})[0];
      let mode='competition';
      if(opts){
        queryRequire(opts.tag==='record'&&opts.fields.length===1&&opts.fields[0][0]==='RankKind');
        mode=queryMapped(new Map([['RankKind.Competition','competition'],['RankKind.Dense','dense'],['RankKind.Ordinal','ordinal']]),querySymbol(opts.fields[0][1]));
      }
      return [{...sort,op:'rank',mode,labels:[queryWord(title)]}];
    }
    case 'Table.Sort':{
      const [,key]=queryArity(node,2);
      const items=key.tag==='literal'?[[key]]:queryEntries(key);
      const fields=[],args=[];
      for(const entry of items){
        queryRequire(entry.length===1||entry.length===2);
        fields.push(queryWord(entry[0]));
        args.push(entry.length===1?'asc':queryMapped(new Map([['Order.Ascending','asc'],['Order.Descending','desc']]),querySymbol(entry[1])));
      }
      return [{op:'sort',fields,args}];
    }
    case 'Table.AddIndexColumn':{
      const [,key,start,delta,type]=queryArity(node,2,5);
      if(type)queryRequire(['Int64.Type','number'].includes(querySymbol(type)));
      return [{op:'index',labels:[queryWord(key)],count:start?queryCount(start):0,delta:delta?queryCount(delta):1}];
    }
    case 'Table.DuplicateColumn':{
      const [,field,label]=queryArity(node,3,4);
      return [{op:'duplicate',fields:[queryWord(field)],labels:[queryWord(label)]}];
    }
    case 'Table.AddColumn':{
      const [,title,row,type]=queryArity(node,3,4);
      const expr=queryEach(row),labels=[queryWord(title)];
      if(type)queryRequire(queryTypeTags.has(querySymbol(type))||querySymbol(type)==='any','Unsupported calculated column type');
      if(expr.tag==='literal'||['#date','#time'].includes(queryFnName(expr))){
        const value=queryValue(expr);
        const kind=type?querySymbol(type):'any';
        queryRequire(!value||kind==='any'||queryTypeTags.get(kind)===({s:'text',n:'number',b:'logical',d:'date',t:'time'})[value[0]]||
          kind==='Int64.Type'&&Number.isSafeInteger(expr.value),'Use the matching type for the fixed value');
        return [{op:'constant',labels,args:[value]}];
      }
      const split=querySplitItem(expr,labels[0]);
      if(split)return [split];
      const calendar=queryDateOperation(expr,labels[0]);
      if(calendar)return [calendar];
      if(expr.tag==='if'){
        try{
          return [queryCases(expr,labels)];
        }catch{/* A nested numerical IF can still be a worksheet expression. */}
      }
      const value=queryAggregates(expr,node.args[0],env,aliases);
      const time=expr.tag==='binary'&&queryFnName(expr.right)==='#duration'&&expr.left.tag==='field'?
        queryFieldType(plan,expr.left.name):null;
      const format=type?querySymbol(type):time;
      const mode=['date','time'].includes(format)?format:'add';
      return [{op:'formula',mode,labels,fields:queryNullInputs(value),args:['='+queryScalar(value)]}];
    }
    case 'Table.SplitColumn':return [querySplitColumns(node)];
    case 'Table.CombineColumns':{
      const [,fields,combiner,name]=queryArity(node,4);
      queryRequire(queryFnName(combiner)==='Combiner.CombineTextByDelimiter');
      const [delimiter,style]=queryArity(combiner,1,2);
      if(style)queryRequire(querySymbol(style)==='QuoteStyle.None');
      return [{op:'combine',fields:queryStrings(fields),args:[queryWord(delimiter)],labels:[queryWord(name)]}];
    }
    case 'Table.ReplaceValue':{
      const [,old,value,kind,cols]=queryArity(node,5);
      const mode=queryMapped(new Map([['Replacer.ReplaceText','part'],['Replacer.ReplaceValue','whole']]),querySymbol(kind));
      return [{op:'replace',fields:queryStrings(cols),args:[queryValue(old),queryValue(value)],mode}];
    }
    case 'Table.ReplaceErrorValues':return queryEntries(queryArity(node,2)[1]).map(pair=>{
      queryRequire(pair.length===2);
      return {op:'errors',fields:[queryWord(pair[0])],args:[queryValue(pair[1])]};
    });
    case 'Table.Unpivot':case 'Table.UnpivotOtherColumns':{
      const [,fields,attribute,value]=queryArity(node,4);
      return [{op:'unpivot',mode:fn==='Table.Unpivot'?'selected':'others',fields:queryStrings(fields),labels:[queryWord(attribute),queryWord(value)]}];
    }
    case 'Table.Group':return [queryGroup(node)];
    case 'Table.Pivot':return [queryPivot(node)];
    case 'Table.RowCount':queryArity(node,1);return [{op:'group',mode:'scalar',fields:[],args:['rows',''],labels:['Count']}];
    default:throw Error('Unsupported M table operation'+(fn?' · '+fn.slice(0,90):'')+'.');
  }
}
function querySource(node,workbook){
  const object=node?.object;
  queryRequire(node.tag==='select'&&node.name==='Content'&&object.tag==='lookup'&&queryFnName(object.object)==='Excel.CurrentWorkbook',
    'Start with an Excel.CurrentWorkbook table, a defined name or a local connection');
  queryArity(object.object,0);
  const key=object.key;
  queryRequire(key.tag==='record'&&key.fields.length===1&&key.fields[0][0]==='Name','Choose an input by name');
  const name=queryWord(key.fields[0][1]);
  const target=tableByName(name,workbook);
  if(target)return {kind:'range',ref:target.table.name+'[#All]'};
  const range=workbook.names?.find(n=>n.scope==null&&n.name.toUpperCase()===name.toUpperCase());
  queryRequire(range,'The input table or range is unavailable');
  return {kind:'range',ref:range.name,header:false};
}
function compileQuery(node,workbook=book,known=new Set((workbook.transforms||[]).map(c=>c.name)),aliases=new Map(),fileCompiler){
  const env=new Map(),stack=new Set();
  let budget=512;
  if(node.tag==='let'){
    for(const {name,node:expr} of node.assignments){
      queryRequire(!env.has(name),'Duplicate M step name');env.set(name,expr);
    }
    node=node.result;
  }
  function input(expr){
    const plan=table(expr);
    if(!plan.join&&plan.source.kind==='range'&&plan.source.header===false&&
       plan.steps.length===1&&plan.steps[0].op==='promote')return {...plan.source,header:true};
    queryRequire(!plan.join&&!plan.steps.length,'Save the second input as a separate connection first');
    return plan.source;
  }
  function second(expr,source){
    return expr.tag==='name'&&source.tag==='name'&&expr.name===source.name?{kind:'current'}:input(expr);
  }
  function parameter(condition,source){
    if(condition.tag!=='binary'||!queryModes.has(condition.op))return;
    let node=condition.right;
    for(let i=0;i<64&&node.tag==='name'&&env.has(node.name);i++)node=env.get(node.name);
    let field,ref,index;
    if(node.tag==='lookup'&&node.object.tag==='select'){
      field=node.object.name;ref=node.object.object;index=node.key;
    }else if(node.tag==='select'&&node.object.tag==='lookup'){
      field=node.name;ref=node.object.object;index=node.object.key;
    }else if(node.tag==='lookup'&&queryFnName(node.object)==='Table.Column'){
      const [table,col]=queryArity(node.object,2);field=queryWord(col);ref=table;index=node.key;
    }else return;
    const count=queryCount(index);queryRequire(count>=0&&count<50000,'Choose a row inside the parameter source');
    return {op:'parameter',mode:queryModes.get(condition.op),fields:[queryField(condition.left)],args:[field],count,other:second(ref,source)};
  }
  function table(expr){
    queryRequire(--budget>=0&&stack.size<96,'Too many nested query steps');
    if(expr.tag==='name'){
      if(!env.has(expr.name)){
        queryRequire(known.has(expr.name),'Use a local table or connection');
        return {source:{kind:'connection',name:expr.name},steps:[]};
      }
      queryRequire(!stack.has(expr.name),'Circular M expression');
      stack.add(expr.name);const result=table(env.get(expr.name));stack.delete(expr.name);
      return result;
    }
    if(fileCompiler){
      const source=fileCompiler.resolve(expr,env);
      if(source)return {source,steps:[]};
    }
    if(expr.tag==='select')return {source:querySource(expr,workbook),steps:[]};
    const fn=queryFnName(expr);
    queryRequire(fn.startsWith('Table.'),'Only local Excel tables and supported table operations are allowed');
    if(fn==='Table.FromList')return {source:querySeries(expr,env),steps:[]};
    if(fn==='Table.Combine'){
      const list=queryList(queryArity(expr,1)[0]);
      queryRequire(list.length>0&&list.length<=33);
      const plan=table(list[0]);
      for(const sub of list.slice(1))plan.steps.push({op:'append',other:input(sub)});
      return plan;
    }
    queryRequire(expr.args.length,'Choose a table input');
    if(fn==='Table.ExpandListColumn'){
      const {source,step}=querySplitRows(expr,env),plan=table(source);
      queryRequire(!plan.join,'Expand the joined columns first');
      plan.steps.push(step);
      return plan;
    }
    const plan=table(expr.args[0]);
    if(fn==='Table.AddColumn'&&!plan.join&&expr.args.length===3&&expr.args[2].tag==='each'){
      const row=expr.args[2].expr;
      if(row.tag==='name'&&row.name!=='_'&&(env.has(row.name)||known.has(row.name))||
        row.tag==='select'&&row.name==='Content'&&row.object.tag==='lookup'){
        plan.join={name:queryWord(expr.args[1]),other:second(row,expr.args[0]),cross:true};
        return plan;
      }
    }
    if(fn==='Table.RemoveColumns'&&plan.join&&['leftAnti','leftSemi'].includes(plan.join.mode)){
      const remove=queryStrings(queryArity(expr,2)[1]);
      const {name,fields,mode,match,other}=plan.join;
      queryRequire(remove.includes(name),'Remove or expand the nested table first');
      plan.steps.push({op:'joinFlat',mode,fields,args:['',...match],other});
      if(remove.length>1)plan.steps.push({op:'drop',fields:remove.filter(s=>s!==name)});
      delete plan.join;return plan;
    }
    if(fn==='Table.AggregateTableColumn'){
      plan.steps.push(queryJoinSummary(expr,plan.join));
      delete plan.join;return plan;
    }
    if(fn==='Table.ExpandTableColumn'){
      const [,column,names,expanded]=queryArity(expr,3,4);
      queryRequire(plan.join&&plan.join.name===queryWord(column),'Only a nested join can be expanded');
      const labels=queryStrings(names),output=expanded?queryStrings(expanded):labels;
      queryRequire(labels.length&&labels.length===output.length);
      const prefix=output[0].slice(0,output[0].length-labels[0].length);
      const uniform=labels.every((name,i)=>prefix+name===output[i]);
      const key=uniform?prefix:'__expanded__.';
      const {fields,match,other,mode}=plan.join;
      if(plan.join.cross)plan.steps.push({op:'cross',labels,args:[key],other});
      else{
        queryRequire(!mode.endsWith('Semi'),'Remove the nested table after a semi join');
        plan.steps.push({op:'join',mode,fields,labels,args:[key,...match],other});
      }
      if(!uniform)plan.steps.push({op:'rename',fields:labels.map(c=>key+c),labels:output});
      delete plan.join;return plan;
    }
    queryRequire(!plan.join,'Expand or summarize the joined columns first');
    if(fn==='Table.NestedJoin'||fn==='Table.Join'){
      const nested=fn==='Table.NestedJoin';
      const [source,left,other,right,name,option]=nested?queryArity(expr,5,6):queryArity(expr,4,5);
      const kind=nested?option:name;
      const mode=kind?queryJoinKind(kind):nested?'left':'inner';
      const fields=queryStrings(left),match=queryStrings(right);
      queryRequire(fields.length>0&&fields.length===match.length);
      const ref=second(other,source);
      if(nested)plan.join={fields,match,name:queryWord(name),mode,other:ref};
      else plan.steps.push({op:'joinFlat',mode,fields,args:['',...match],other:ref});
    }else plan.steps.push(...queryOperation(expr,plan,env,aliases,condition=>parameter(condition,expr.args[0])));
    queryRequire(plan.steps.length<=64,'Use up to 64 steps per query');
    return plan;
  }
  const plan=table(node);
  queryRequire(!plan.join,'Expand the joined columns first');
  validTransform(plan,fileCompiler?.validate);
  return plan;
}
function compileQueryText(text,workbook=book){
  const items=readQuerySection(text);
  queryRequire(items.length===1,'Paste one query at a time');
  const [{node,error}]=items;
  if(error)throw Error(error);
  return compileQuery(node,workbook);
}

function queryAggregates(expression,source,env,aliases=new Map()){
  const permitted=new Map([['sum','SUM'],['average','AVERAGE'],['min','MIN'],['max','MAX'],['median','MEDIAN']]);
  function same(item){
    for(let depth=0;depth<64&&item?.tag==='name'&&env.has(item.name);depth++)item=env.get(item.name);
    return item;
  }
  function resolve(node,depth=0){
    queryRequire(depth<48,'Use a shorter calculated column');
    const emit=expr=>resolve(expr,depth+1);
    if(node.tag==='binary')return {...node,left:emit(node.left),right:emit(node.right)};
    if(node.tag==='if')return {...node,test:emit(node.test),yes:emit(node.yes),no:emit(node.no)};
    if(node.tag==='call'){
      const name=queryFnName(node);
      const reference=env.get(name)||aliases.get(name);
      if(reference){
        const macro=queryLambda(reference);
        queryRequire(macro&&macro.params.length===node.args.length&&macro.params.length<=16,'Unsupported M helper');
        const replacements=new Map(macro.params.map((param,i)=>[param,node.args[i]]));
        queryRequire(replacements.size===node.args.length&&node.args.every(arg=>['field','literal'].includes(arg.tag)),'Use fields or literals in an arithmetic helper');
        return queryInline(macro.body,replacements,same(source),same);
      }
      const op=queryReducers.get(queryFnName(node)),field=node.args[0];
      if(permitted.has(op)&&node.args.length===1&&field.tag==='select'&&same(field.object)===same(source))
        return {tag:'aggregate',fn:permitted.get(op),field:field.name};
      return {...node,args:node.args.map(emit)};
    }
    if(node.tag!=='name')return node;
    const value=same(node);
    if(value.tag==='select'&&value.object.tag==='lookup'&&value.object.key.tag==='literal'&&value.object.key.value===0){
      const table=same(value.object.object);
      if(queryFnName(table)==='Table.Group'&&same(table.args[0])===same(source)){
        const group=queryGroup(table),index=group.labels.indexOf(value.name),op=group.args[index*2];
        if(group.fields.length===0&&index!==-1&&permitted.has(op))return {tag:'aggregate',fn:permitted.get(op),field:group.args[2*index+1]};
      }
    }
    return node;
  }
  return resolve(expression);
}

// Recognize a bounded arithmetic expression, including the common ranking
// idiom that counts strictly greater rows. Substitution accepts only literal
// arguments or row fields. It cannot recursively invoke another helper.
function queryLambda(node){
  if(node.tag==='let'&&node.result.tag==='name'&&node.assignments.length===1&&node.assignments[0].name===node.result.name)
    node=node.assignments[0].node;
  return node.tag==='lambda'?node:null;
}
function queryInline(node,replacements,source,same,depth=0){
  queryRequire(depth<32,'Use a shorter arithmetic helper');
  const inline=n=>queryInline(n,replacements,source,same,depth+1);
  if(node.tag==='literal')return node;
  if(node.tag==='name'&&replacements.has(node.name))return replacements.get(node.name);
  if(node.tag==='negative')return {...node,sub:inline(node.sub)};
  if(node.tag==='binary'&&node.op==='+'&&node.right.tag==='literal'&&node.right.value===1&&queryFnName(node.left)==='Table.RowCount'){
    const filter=queryArity(node.left,1)[0];
    queryRequire(queryFnName(filter)==='Table.SelectRows');
    const [target,condition]=queryArity(filter,2),test=queryEach(condition);
    queryRequire(same(target)===source&&test.tag==='binary'&&['<','>'].includes(test.op));
    const field=queryField(test.left),arg=replacements.get(querySymbol(test.right));
    queryRequire(queryField(arg)===field,'A rank must use the same input column');
    return {tag:'rank',field,order:test.op==='>'?0:1};
  }
  if(node.tag==='binary')return {...node,left:inline(node.left),right:inline(node.right)};
  throw Error('Only simple arithmetic helpers are supported.');
}

function queryFieldType(plan,name){
  for(const step of plan.steps.slice().reverse()){
    if(step.op==='type'&&step.fields.includes(name))return step.mode;
    const i=step.labels?.indexOf(name)??-1;
    if(i<0)continue;
    if(step.op==='rename'||step.op==='duplicate'){name=step.fields[i];continue}
    if(step.op==='date')return /^(StartOf|EndOf|Add)/.test(step.mode)?'date':null;
    if(step.op==='group'&&['min','max','first','last'].includes(step.args[2*i])){name=step.args[2*i+1];continue}
    if(step.op==='formula')return step.mode;
    break;
  }
}
