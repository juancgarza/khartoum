"use strict";
// Excel stores spill, trim and explicit intersection operators as future
// functions. Only transform complete operands, outside literals and table
// selectors. Cell addressing and formula evaluation still belong to Blood.
function excelGroupEnd(text,open){
  let depth=0;
  for(let i=open;i<text.length;i++){
    const c=text[i];
    if(c==='"'||c==="'"){
      while(++i<text.length){
        if(text[i]!==c)continue;
        if(text[i+1]===c){i++;continue}
        break;
      }
    }else if(c==='['){
      i=bracketEnd(text,i)-1;
      if(i<0)return -1;
    }else if(c==='('||c==='{')depth++;
    else if((c===')'||c==='}')&&!--depth)return i+1;
  }
  return -1;
}
function excelOperandEnd(text,start){
  let i=start;
  while(/[\s@+-]/.test(text[i]||''))i++;
  if(i>=text.length)return -1;
  if(text[i]==='('||text[i]==='{')return excelGroupEnd(text,i);
  if(text[i]==='[')return bracketEnd(text,i);
  const m=/^(?:"(?:[^"]|"")*"|(?:'(?:[^']|'')*'!|[\p{L}\p{N}_.]+!)?[\p{L}\p{N}_.$\\]+(?::[\p{L}\p{N}_.$\\]+)?)/u.exec(text.slice(i));
  if(!m)return -1;
  i+=m[0].length;
  if(text[i]==='[')return bracketEnd(text,i);
  if(text[i]==='#')return i+1;
  const group=/^\s*\(/.exec(text.slice(i));
  if(group)return excelGroupEnd(text,i+group[0].length-1);
  return i;
}
const excelTrimKinds={'.:':'LEADING',':.':'TRAILING','.:.':'ALL'};
function excelTrimOperand(inside,kind){
  const operator=Object.keys(excelTrimKinds).find(key=>excelTrimKinds[key]===kind);
  const value=inside.trim(),[ref]=tokensOf('='+value);
  if(ref?.token.Range&&ref.raw===value&&ref.separator===':'){
    return ref.prefix+value.slice(ref.prefix.length).replace(':',operator);
  }
  // A producer can also write a name or a nested expression. Dots would
  // change its syntax. Preserve that expression with the long form.
  const mode=operator==='.:.'?3:operator==='.:'?1:2;
  return 'TRIMRANGE('+inside+','+mode+','+mode+')';
}
function excelIntersections(text,encode,depth=0){
  if(depth>=128||!(encode?text.includes('@'):/_xlfn\.(?:SINGLE|ANCHORARRAY|_TRO_\w+)\s*\(/i.test(text)))return text;
  const lex=/"(?:[^"]|"")*"|'(?:[^']|'')*'|@|(?<![\p{L}\p{N}_.])_xlfn\.(SINGLE|ANCHORARRAY|_TRO_(?:LEADING|TRAILING|ALL))\s*\(/giu;
  const masked=maskedTables(text);
  let result='',from=0,m;
  while((m=lex.exec(masked))){
    if(encode?m[0]!=='@':!m[1])continue;
    const end=encode?excelOperandEnd(text,lex.lastIndex):excelGroupEnd(text,lex.lastIndex-1);
    if(end<=lex.lastIndex)continue;
    const inside=excelIntersections(text.slice(lex.lastIndex,encode?end:end-1),encode,depth+1);
    result+=text.slice(from,m.index);
    if(encode)result+='_xlfn.SINGLE('+inside+')';
    else if(m[1].toUpperCase()==='ANCHORARRAY')result+=inside+'#';
    else if(/^_TRO_/i.test(m[1]))result+=excelTrimOperand(inside,m[1].toUpperCase().slice(5));
    else result+=excelOperandEnd(inside,0)===inside.length?'@'+inside:'@('+inside+')';
    from=end;lex.lastIndex=end;
  }
  return result+text.slice(from);
}
function excelOperators(text){
  if(/\.:|:\./.test(text)){
    text=editReferences('='+text,({token,raw,prefix,separator})=>{
      if(!token.Range||separator===':')return;
      const range=prefix+raw.slice(prefix.length).replace(separator,':');
      return '_xlfn._TRO_'+excelTrimKinds[separator]+'('+range+')';
    }).slice(1);
  }
  if(text.includes('#')){
    const chars=Array.from(text);
    for(const {token,start,end,raw} of tokensOf('='+text).reverse()){
      if(token.Reference&&chars[end]==='#')chars.splice(start,end-start+1,'_xlfn.ANCHORARRAY('+raw+')');
    }
    text=chars.join('');
  }
  return excelIntersections(text,true);
}
