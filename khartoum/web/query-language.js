"use strict";
// A small reader for Power Query's M syntax. This is a parser only. A second
// pass accepts a fixed set of tabular operations and builds a normal Blood
// data plan. No host objects or executable source are exposed to a query.
function queryLex(text){
  if(typeof text!=='string'||text.length>1048576)throw Error('Use a query under 1 MiB.');
  const tokens=[];
  const number=/^(?:[0-9]+(?:\.[0-9]+)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?/;
  const ident=/^#?[\p{L}_][\p{L}\p{N}_.]*/u;
  function decode(value){
    return value.replace(/#\(([^()]*)\)/g,(_,escaped)=>escaped.split(',').map(s=>{
      if(s==='lf')return '\n';
      if(s==='cr')return '\r';
      if(s==='tab')return '\t';
      if(s==='#')return '#';
      if(/^(?:[a-f0-9]{4}|[a-f0-9]{8})$/i.test(s)&&parseInt(s,16)<=0x10ffff)return String.fromCodePoint(parseInt(s,16));
      throw Error('Unsupported M character escape.');
    }).join(''));
  }
  for(let i=0;i<text.length;){
    const start=i;
    if(tokens.length>=60000)throw Error('This query has too many tokens.');
    if(/\s/.test(text[i])){i++;continue}
    if(text.startsWith('//',i)){while(i<text.length&&!/[\r\n]/.test(text[i]))i++;continue}
    if(text.startsWith('/*',i)){
      const end=text.indexOf('*/',i+2);
      if(end<0)throw Error('Unclosed M comment.');
      i=end+2;continue;
    }
    if(text[i]==='"'||text.startsWith('#"',i)){
      const quoted=text[i]==='#';
      i+=quoted?2:1;
      let raw='',closed=false;
      while(i<text.length){
        const end=text.indexOf('"',i);
        if(end===-1)break;
        raw+=text.slice(i,end);i=end+1;
        if(text[i]!=='"'){closed=true;break}
        raw+='"';i++;
      }
      if(!closed)throw Error('Unclosed string or quoted identifier.');
      tokens.push({kind:quoted?'quoted':'text',value:decode(raw),start});continue;
    }
    const n=number.exec(text.slice(i));
    if(n){
      if(!Number.isFinite(+n[0]))throw Error('Use a finite number.');
      tokens.push({kind:'number',value:Number(n[0]),start});i+=n[0].length;continue;
    }
    const id=ident.exec(text.slice(i));
    if(id){tokens.push({kind:'id',value:id[0],start});i+=id[0].length;continue}
    const symbol=['>=','<=','<>','=>','..','??'].find(s=>text.startsWith(s,i))||text[i];
    tokens.push({kind:'symbol',value:symbol,start});i+=symbol.length;
  }
  return tokens;
}
function readQueryTokens(tokens){
  const precedence={or:1,and:2,is:3,'=':3,'<>':3,'>':3,'<':3,'>=':3,'<=':3,'&':4,'+':4,'-':4,'*':5,'/':5};
  let pos=0,budget=9000;
  const peek=()=>tokens[pos];
  const value=()=>['id','symbol'].includes(peek()?.kind)?peek().value:null;
  const accept=key=>{if(value()!==key)return false;pos++;return true};
  const fail=message=>{throw Error(message+(peek()?' near character '+(peek().start+1):' at the end of the query')+'.')};
  const need=key=>{if(!accept(key))fail('Expected '+key)};
  function label(){
    if(!['id','quoted'].includes(peek()?.kind))fail('Expected an M name');
    return tokens[pos++].value;
  }
  function column(){
    const parts=[];
    while(['quoted','id','number'].includes(peek()?.kind))parts.push(tokens[pos++].value);
    if(!parts.length)fail('Expected a column name');
    return parts.join(' ');
  }
  function list(depth,end){
    const items=[];
    if(!accept(end)){
      do{items.push(expression(depth+1))}while(accept(','));
      need(end);
    }
    return items;
  }
  function atom(depth){
    if(accept('let')){
      const assignments=[];
      do{
        const name=label();need('=');
        assignments.push({name,node:expression(depth+1)});
      }while(accept(','));
      need('in');return {tag:'let',assignments,result:expression(depth+1)};
    }
    if(accept('try')){
      const expr=expression(depth+1);need('otherwise');
      return {tag:'try',expr,fallback:expression(depth+1)};
    }
    if(accept('if')){
      const test=expression(depth+1);need('then');const yes=expression(depth+1);need('else');
      return {tag:'if',test,yes,no:expression(depth+1)};
    }
    if(accept('each'))return {tag:'each',expr:expression(depth+1)};
    if(accept('type')){
      if(accept('{')){
        const nullable=accept('nullable');
        const name=label();need('}');
        const item=name==='text'||nullable?{tag:'type',name,nullable}:{tag:'name',name};
        return {tag:'listType',item};
      }
      const nullable=accept('nullable');
      return {tag:'type',name:label(),nullable};
    }
    if(accept('(')){
      const start=pos,params=[];
      while(['quoted','id'].includes(peek()?.kind)){
        params.push(label());if(!accept(','))break;
      }
      if(accept(')')&&accept('=>'))return {tag:'lambda',params,body:expression(depth+1)};
      pos=start;const result=expression(depth+1);need(')');return result;
    }
    if(accept('{'))return {tag:'list',items:list(depth,'}')};
    if(accept('[')){
      if(accept(']'))return {tag:'record',fields:[]};
      const name=column();
      if(accept(']'))return {tag:'field',name};
      need('=');
      const fields=[[name,expression(depth+1)]];
      while(accept(',')){const key=column();need('=');fields.push([key,expression(depth+1)])}
      need(']');return {tag:'record',fields};
    }
    if(accept('null'))return {tag:'literal',value:null};
    if(accept('true'))return {tag:'literal',value:true};
    if(accept('false'))return {tag:'literal',value:false};
    if(accept('-')){
      const sub=expression(depth+1,6);
      return sub.tag==='literal'&&typeof sub.value==='number'?{tag:'literal',value:-sub.value}:{tag:'negative',sub};
    }
    if(accept('not'))return {tag:'not',sub:expression(depth+1,6)};
    if(['number','text'].includes(peek()?.kind))return {tag:'literal',value:tokens[pos++].value};
    return {tag:'name',name:label()};
  }
  function expression(depth=0,min=0){
    if(depth>96||--budget<0)fail('The query is too complex');
    let result=atom(depth),postfix=0;
    for(;;){
      if(++postfix>160)fail('Use a shorter expression');
      if(accept('('))result={tag:'call',fn:result,args:list(depth,')')};
      else if(accept('meta'))result={tag:'meta',base:result,meta:expression(depth+1,7)};
      else if(accept('[')){
        result={tag:'select',object:result,name:column()};need(']');
      }else if(accept('{')){
        result={tag:'lookup',object:result,key:expression(depth+1)};need('}');
        if(accept('?'))result={tag:'optional',item:result};
      }else{
        const op=value(),priority=Object.hasOwn(precedence,op)?precedence[op]:0;
        if(!priority||priority<min)return result;
        pos++;
        result={tag:'binary',left:result,op,right:expression(depth+1,priority+1)};
      }
    }
  }
  const root=expression();
  if(pos!==tokens.length)fail('Unexpected M syntax');
  return root;
}
function readQuerySection(text){
  const tokens=queryLex(text),queries=[];
  let start=0;
  for(let i=0;i<=tokens.length;i++){
    if(i<tokens.length&&(tokens[i].kind!=='symbol'||tokens[i].value!==';'))continue;
    const section=tokens.slice(start,i);start=i+1;
    if(!section.length)continue;
    if(section[0].kind==='id'&&section[0].value==='section'){
      if(section.length!==2||section[1].value!=='Section1')throw Error('Use section Section1.');
      continue;
    }
    if(queries.length>=100)throw Error('Use at most 100 queries.');
    let name;
    if(section[0].kind==='id'&&section[0].value==='shared'){
      if(!['id','quoted'].includes(section[1]?.kind)||section[2]?.value!=='='||section[2].kind!=='symbol')
        throw Error('Each shared query needs a name and an expression.');
      name=section[1].value;section.splice(0,3);
    }
    try{queries.push({name,node:readQueryTokens(section)})}
    catch(error){queries.push({name,error:error.message})}
  }
  if(!queries.length)throw Error('Enter an M expression.');
  return queries;
}
