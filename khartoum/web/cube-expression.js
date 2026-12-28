"use strict";
// Parse a numerical subset of DAX into column indices and arithmetic
// instructions for Blood. Imported text never becomes a worksheet formula.
// Keep source positions so table and column renames change only their uses.
const measureReducers=new Set(['SUM','AVERAGE','MIN','MAX','COUNT','COUNTA','DISTINCTCOUNT','PRODUCT','STDEV.S','STDEV.P','VAR.S','VAR.P']);
const measureIterators=new Set(['SUMX','AVERAGEX','MINX','MAXX','COUNTX','PRODUCTX']);
const measureScalar=new Map([['ABS',1],['ISBLANK',1],['ROUND',2],['MIN',2],['MAX',2],['IF',3],['DIVIDE',3]]);
const measurePrecedence=new Map([['=',1],['<>',1],['<',1],['<=',1],['>',1],['>=',1],['+',2],['-',2],['*',3],['/',3],['^',4]]);
const measureChecks=new Set(['ISFILTERED','HASONEFILTER','HASONEVALUE','ISCROSSFILTERED','SELECTEDVALUE']);
const measureReplaces=(primary,b,a)=>b.mode!=='K'&&(b.table===a.table&&(!b.field||a.field===b.field)||b.table===primary&&!b.field);
const measureLiteral=s=>Array.from(s,ch=>ch.codePointAt(0)).join('.');
const measureText=s=>s?String.fromCodePoint(...s.split('.').map(Number)):'';
function measureMask(name,language=1033){
  const currency=({1033:'$',2057:'£',3081:'$',4105:'$',5129:'$',6153:'€'})[language||1033];
  const named={STANDARD:'#,##0.00',FIXED:'0.00',PERCENT:'0.00%',SCIENTIFIC:'0.00E+00','GENERAL NUMBER':'General',
    CURRENCY:currency&&currency+'#,##0.00;('+currency+'#,##0.00)'};
  const mask=named[name.toUpperCase()]||name;
  if(mask.length>100||mask!=='General'&&(!/[#0]/.test(mask)||!/^[£$€¥#0E,.\-+% ();]+$/.test(mask)))throw Error('Use a numeric FORMAT mask.');
  return mask;
}
const measureTableToken=name=>"'"+name.replaceAll("'","''")+"'";
const measureColumnToken=name=>'['+name.replaceAll(']',']]')+']';
function parseMeasure(text){
  if(typeof text!=='string'||!text.trim()||text.length>4096)throw Error('Enter a formula of up to 4,096 characters.');
  const tokens=[],lex=/\s+|"(?:[^"]|"")*"|'(?:[^']|'')+'|\[(?:[^\]]|\]\])+\]|(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?|[\p{L}_][\p{L}\p{N}_.]*|<>|<=|>=|[()+\-*/^,=<>]/uy;
  while(lex.lastIndex<text.length){
    const start=lex.lastIndex,raw=lex.exec(text)?.[0];
    if(!raw)throw Error('Unexpected character at '+(start+1)+'. Use table columns and numeric expressions.');
    if(!raw.trim())continue;
    if(tokens.length>512)throw Error('Use a shorter measure formula.');
    const first=raw[0],kind=first==='"'?'literal':first==='['?'field':first==="'"?'table':/^[\p{L}_]/u.test(first)?'name':
      /^[\d.]/.test(first)?'number':'operator';
    const value=kind==='literal'?raw.slice(1,-1).replaceAll('""','"'):kind==='table'?raw.slice(1,-1).replaceAll("''","'"):kind==='field'?raw.slice(1,-1).replaceAll(']]',']'):raw;
    tokens.push({kind,value,start,end:lex.lastIndex});
  }
  let i=tokens[0]?.value==='='?1:0;
  const eat=c=>tokens[i]?.kind==='operator'&&tokens[i]?.value===c?(i++,true):false;
  const expect=c=>{if(!eat(c))throw Error('Expected “'+c+'” at '+((tokens[i]?.start??text.length)+1)+'.')};
  function primary(depth){
    if(depth>48)throw Error('Use fewer nested operations.');
    if(eat('-'))return {op:'NEG',args:[primary(depth+1)]};
    if(eat('+'))return primary(depth+1);
    if(eat('(')){const v=read(1,depth+1);expect(')');return v}
    const t=tokens[i++];
    if(!t)throw Error('Complete the expression.');
    if(t.kind==='number'&&Number.isFinite(+t.value))return {number:+t.value};
    if(t.kind==='literal')return {literal:t.value};
    if(t.kind==='field')return {field:t};
    if(t.kind==='name'||t.kind==='table'){
      if(t.kind==='name'&&eat('(')){
        const args=[];
        if(!eat(')')){
          do{args.push(read(1,depth+1))}while(eat(','));
          expect(')');
        }
        return {op:t.value.toUpperCase(),args,call:true};
      }
      if(tokens[i]?.kind==='field')return {table:t,field:tokens[i++]};
      return {table:t};
    }
    throw Error('Expected a number, [measure], column or function at '+(t.start+1)+'.');
  }
  function read(min,depth){
    let a=primary(depth);
    while(tokens[i]?.kind==='operator'&&measurePrecedence.get(tokens[i].value)>=min){
      const op=tokens[i++].value;
      a={op,args:[a,read(measurePrecedence.get(op)+1,depth+1)]};
    }
    return a;
  }
  const result=read(1,0);
  if(i!==tokens.length)throw Error('Check the expression at '+(tokens[i].start+1)+'.');
  return result;
}
function compileMeasures(data,tables,targets=data.measures){
  const all=new Map(tables.map(t=>[t.name.toUpperCase(),t]));
  const names=new Map(data.measures.map(m=>[m.name.toUpperCase(),m]));
  const fact=all.get(data.table.toUpperCase());
  const trees=new Map(),plans=new Map();
  const fail=(m,msg)=>{throw Error((m.name||'Measure')+' · '+msg)};
  function build(metric){
    const inputs=[],ids=new Map(),refs=[],open=new Set();
    let cost=0,conditions=[];
    const simple=(op,column)=>register({op,column,id:op==='COUNTROWS'?0:field(fact,column)});
    function field(table,name){
      const id=table.columns.findIndex(c=>c.name.toUpperCase()===name.toUpperCase());
      if(id<0)fail(metric,'No column '+measureColumnToken(name)+' in '+table.name+'.');
      return id;
    }
    function register(input){
      const key=input.op+':'+(input.row?input.row.join(' '):input.id)+conditions.map(c=>c.key).join('');
      if(!ids.has(key)){
        if(inputs.length>=64)fail(metric,'Use at most 64 different aggregates.');
        ids.set(key,inputs.length);inputs.push({...input,key,conditions});
      }
      return ['g'+ids.get(key)];
    }
    function column(node,related,tableOnly=false){
      if(!node||node.op||node.number!=null||node.literal!=null||tableOnly===!!node.field)fail(metric,tableOnly?'Choose the transaction table.':'Expected a table column.');
      const table=node.table?all.get(node.table.value.toUpperCase()):fact;
      if(!table||!related&&table!==fact)fail(metric,'Use '+data.table+(tableOnly?' here.':' columns, or RELATED inside a row expression.'));
      const link=related?data.links.findIndex(l=>l.table===table.name):-1;
      if(related&&link===-1)fail(metric,'Connect the lookup table before using RELATED.');
      const id=tableOnly?0:field(table,node.field.value);
      if(open.size===1)refs.push({node,table:table.name,column:tableOnly?null:table.columns[id].name});
      return {id,link,table:table.name,field:tableOnly?'':table.columns[id].name};
    }
    function contextField(node,allowTable=false){
      const related=!!node?.table&&node.table.value.toUpperCase()!==fact.name.toUpperCase();
      const tableOnly=allowTable&&node?.table&&!node.field;
      const result=column(node,related,!!tableOnly);
      if(tableOnly)result.id=16384;
      return result;
    }
    function condition(expr){
      if(expr.call&&expr.op==='OR'&&expr.args.length===2){
        const [a,b]=expr.args.map(condition);
        if(a.table!==b.table||a.field!==b.field||a.op!=='='||b.op!=='='||
           typeof a.literal!=='string'||typeof b.literal!=='string'||a.alternative!=null||b.alternative!=null)
          fail(metric,'Use two text comparisons on the same field in OR.');
        return {...a,alternative:b.literal,key:a.key+'~'+measureLiteral(b.literal)};
      }
      let mode='R';
      if(expr.call&&['ALL','REMOVEFILTERS'].includes(expr.op)&&expr.args.length===1){
        const target=contextField(expr.args[0],true);
        return {...target,mode:'A',key:'|A~'+(target.link+1)+'~'+target.id};
      }
      let source;
      if(expr.call&&expr.op==='KEEPFILTERS'&&expr.args.length===1){mode='K';expr=expr.args[0]}
      if(expr.call&&expr.op==='FILTER'&&expr.args.length===2){
        mode='K';source=contextField(expr.args[0],true);expr=expr.args[1];
        if(source.field)fail(metric,'FILTER needs a table.');
      }
      if(expr.call||measurePrecedence.get(expr.op)!==1)fail(metric,'Use a column comparison in CALCULATE.');
      const [left,right]=expr.args,target=contextField(left);
      if(source&&source.table!==target.table)fail(metric,'Use a column of '+source.table+' inside FILTER.');
      let literal,typed;
      if(right.literal!=null&&Array.from(right.literal).length<=255){
        literal=right.literal;typed='s'+measureLiteral(literal);
      }else if(right.number!=null||right.op==='NEG'&&right.args[0].number!=null){
        literal=right.number??-right.args[0].number;typed='n'+literal;
      }else if(right.op==='BLANK'&&!right.args.length){literal=null;typed='b'}
      else if((right.op==='TRUE'||right.op==='FALSE')&&!right.args.length){literal=right.op==='TRUE';typed=literal?'t':'f'}
      else fail(metric,'Compare to a number, text, Boolean or BLANK().');
      const key='|'+[mode,target.link+1,target.id,expr.op,typed].join('~');
      return {...target,mode,op:expr.op,literal,key};
    }
    function resolve(m){
      if(open.has(m))fail(metric,'Circular reference to '+measureColumnToken(m.name)+'.');
      if(open.size>=32)fail(metric,'Use fewer nested measures.');
      if(m.op!=='FORMULA')return simple(m.op,m.column);
      open.add(m);
      if(!trees.has(m))trees.set(m,parseMeasure(m.formula));
      const result=code(trees.get(m),false,true,m);
      open.delete(m);return result;
    }
    function code(node,row,allowText=false,owner=metric){
      if(++cost>1024)fail(metric,'Use fewer operations or measure references.');
      if(node.literal!=null)fail(metric,'Use text only in a column comparison or FORMAT mask.');
      if(node.number!=null)return ['#'+String(node.number)];
      if(node.field){
        if(row)return ['c'+column(node,false).id];
        const m=names.get(node.field.value.toUpperCase());
        if(!m||node.table&&node.table.value.toUpperCase()!==data.table.toUpperCase())
          fail(metric,'Unknown measure '+measureColumnToken(node.field.value)+'. Aggregate columns with SUM or SUMX.');
        if(open.size===1)refs.push({node,measure:m.name,table:node.table&&data.table});
        return resolve(m);
      }
      if(node.table)fail(metric,'Use a column, such as '+data.table+'[Amount].');
      const {op,args,call}=node;
      if(!call)return args.flatMap(a=>code(a,row)).concat(op);
      if(op==='BLANK'&&!args.length)return ['BLANK'];
      if(!row&&op==='FORMAT'&&args.length===2&&args[1].literal!=null&&allowText){
        const mask=measureMask(args[1].literal,owner.language);
        return [...code(args[0],false),'f'+measureLiteral(mask)];
      }
      if(!row&&op==='IF'&&[2,3].includes(args.length)){
        return [...code(args[0],false),...code(args[1],false,allowText,owner),
          ...(args[2]?code(args[2],false,allowText,owner):['BLANK']),op];
      }
      if(!row&&op==='CALCULATE'&&args.length){
        const old=conditions;
        const [value,scope,last]=args;
        // Filtering a lookup by the ledger counts each matching key once.
        // This is a semijoin. Repeated orders do not duplicate a customer.
        if(args.length===2&&value.op==='COUNTROWS'&&value.args.length===1&&scope.table&&!scope.field){
          const dim=contextField(value.args[0],true);
          const from=contextField(scope,true);
          if(dim.link<0||dim.field||(data.links[dim.link].from||fact.name)!==from.table)
            fail(metric,'Count rows from a direct lookup of the filtering table.');
          return register({op:'MATCHEDCOUNT',keySource:dim,from:from.table,id:(from.link+1)+'.'+dim.link});
        }
        let next;
        if(args.length===3&&scope.table&&!scope.field){
          const table=contextField(scope,true),predicate=condition(last);
          if(table.table!==predicate.table||predicate.mode!=='R')fail(metric,'Use a comparison on the selected table.');
          next=[{...predicate,mode:'K',key:predicate.key.replace('|R~','|K~')}];
        }else next=args.slice(1).map(condition);
        conditions=conditions.filter(a=>!next.some(b=>measureReplaces(fact.name,b,a))).concat(next);
        if(conditions.length>16)fail(metric,'Use at most 16 filters per aggregate.');
        const result=code(args[0],false,allowText,owner);
        conditions=old;
        return result;
      }
      if(!row&&measureChecks.has(op)&&args.length===1){
        const target=contextField(args[0],op==='ISFILTERED'||op==='ISCROSSFILTERED');
        return register({op,target,id:(target.link+1)+'.'+target.id});
      }
      if(!row&&op==='SELECTEDVALUE'&&args.length===2){
        const field={...node,args:args.slice(0,1)};
        return [...code({...field,op:'HASONEVALUE'},false),...code(field,false),...code(args[1],false),'IF'];
      }
      if(!row&&op==='COUNTROWS'&&args.length<=1){
        if(!args.length)return simple(op,'');
        const source=args[0];
        if(source.op==='VALUES'&&source.args.length===1)
          return code({call:true,op:'DISTINCTCOUNT',args:source.args},false);
        const table=contextField(source,true);
        if(table.field)fail(metric,'Pass a table to COUNTROWS.');
        if(table.link<0)return simple(op,'');
        return register({op,lookup:table,id:(table.link+1)+'.0'});
      }
      if(!row&&measureReducers.has(op)&&args.length===1){
        const lookup=contextField(args[0]);
        if(lookup.link<0)return simple(op,lookup.field);
        return register({op,lookup,column:lookup.field,id:(lookup.link+1)+'.'+lookup.id});
      }
      if(!row&&measureIterators.has(op)&&args.length===2){
        const source=args[0],allRows=source.op==='ALL'&&source.args.length===1;
        column(allRows?source.args[0]:source,false,true);
        const old=conditions;
        if(allRows)conditions=[condition(source)];
        const value=register({op,row:code(args[1],true)});
        conditions=old;
        return value;
      }
      if(row&&op==='RELATED'&&args.length===1){
        const {id,link}=column(args[0],true);
        return ['r'+link+'.'+id];
      }
      if(op==='COALESCE'&&args.length>=2)return args.flatMap(a=>code(a,row)).concat(Array(args.length-1).fill(op));
      if(op==='DIVIDE'&&args.length===3&&args[2].number==null&&!(args[2].op==='NEG'&&args[2].args[0]?.number!=null)&&args[2].op!=='BLANK')
        fail(metric,'Use a constant alternate result in DIVIDE.');
      if((op==='DIVIDE'||op==='IF')&&args.length===2)return args.flatMap(a=>code(a,row)).concat('BLANK',op);
      if(measureScalar.get(op)===args.length)return args.flatMap(a=>code(a,row)).concat(op);
      fail(metric,'Check '+op+' and its arguments.'+(row?' Use columns and RELATED inside an iterator.':''));
    }
    const output=resolve(metric),source=[...inputs.map(i=>i.key),output.join(' ')].join(';');
    if(source.length>4096||output.length>512||inputs.some(i=>i.row?.length>512))fail(metric,'Use a shorter expression.');
    return {inputs,output,source,refs};
  }
  for(const metric of targets)if(metric.op==='FORMULA')plans.set(metric,build(metric));
  return plans;
}
function changeMeasureReferences(data,tables,rewrite){
  const plans=compileMeasures(data,tables),changes=[];
  for(const [m,{refs}] of plans){
    const edits=[];
    for(const r of refs)rewrite(r,(token,value)=>{if(token)edits.push({...token,value})},m);
    if(!edits.length)continue;
    let text=m.formula;
    for(const t of edits.sort((a,b)=>b.start-a.start))text=text.slice(0,t.start)+t.value+text.slice(t.end);
    changes.push([m,text]);
  }
  for(const [m,text] of changes)m.formula=text;
}
