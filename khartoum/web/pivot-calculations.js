"use strict";
// A calculated field uses the sums in the current PivotTable intersection.
// Tokenize only the scalar expression and field placeholders here. Emit a
// regular worksheet formula for Blood, including at subtotals and totals.
// A cache formula from an XLSX file never gets access to worksheet addresses,
// names, connections, macros, user functions or arbitrary JavaScript.
const pivotScalarFunctions=new Set((
  'ABS ACOS ASIN ATAN ATAN2 AND AVERAGE CEILING CEILING.MATH CHOOSE COS COUNT COUNTA DATE DAY DAYS '+
  'EVEN EXACT EXP FALSE FLOOR FLOOR.MATH IF IFERROR IFNA INT ISBLANK ISERR ISERROR ISNA ISNUMBER '+
  'ISTEXT LEFT LEN LN LOG LOG10 LOWER MAX MID MIN MOD MONTH MROUND N NA NOT ODD OR PI POWER PRODUCT '+
  'QUOTIENT RIGHT ROUND ROUNDDOWN ROUNDUP SIGN SIN SQRT SUM SUMSQ TAN TEXT TIME TRIM TRUE TRUNC UPPER VALUE XOR YEAR'
).split(' '));
function checkPivotCalculations(defs){
  if(defs==null)return;
  const keys=new Set();
  if(!Array.isArray(defs)||defs.length>64)throw Error('Use up to 64 calculated fields per report.');
  for(const def of defs){
    if(!def||typeof def.name!=='string'||!def.name.trim()||def.name.length>255||/[\x00-\x1f]/.test(def.name)||
       typeof def.formula!=='string'||!def.formula.trim()||def.formula.length>8192||
       (def.format!=null&&(typeof def.format!=='string'||def.format.length>255)))
      throw Error('Check the name, formula and number format of the calculated field.');
    const key=def.name.toUpperCase();
    if(keys.has(key))throw Error('There is already a calculated field named '+def.name+'.');
    keys.add(key);
  }
}
function pivotFieldName(name){
  return /^[\p{L}_][\p{L}\p{M}\p{N}._]*$/u.test(name)&&!isA1Address(name)&&!/^(TRUE|FALSE)$/i.test(name)?
    name:"'"+name.replaceAll("'","''")+"'";
}
function pivotTokens(formula){
  const input=formula.trim().replace(/^=/,'');
  const lex=/\s+|"(?:[^"]|"")*"|'(?:[^']|'')+'|#(?:N\/A|NAME\?|REF!|NUM!|NULL!|VALUE!|DIV\/0!)|(?:\d+(?:\.\d*)?|\.\d+)(?:E[+-]?\d+)?|[\p{L}_][\p{L}\p{N}\p{M}_.]*|<>|[<>]=|[+*/^&%=()<>,\-]/iuy;
  let at=0,wantValue=true;
  const tokens=[],stack=[];
  const error=()=>Error('Check the calculated field near “'+input.slice(at,at+25)+'”. Use source fields or constants.');
  while(at<input.length){
    lex.lastIndex=at;
    const match=lex.exec(input);
    if(!match)throw error();
    const raw=match[0],upper=raw.toUpperCase(),end=lex.lastIndex;
    if(/^\s/.test(raw)){at=end;continue}
    if(tokens.length>=1024)throw Error('Shorten the calculated field formula.');
    let part=raw;
    if(raw==='('){
      if(!wantValue||stack.length>=64)throw error();
      stack.push({call:false});
    }else if(raw===')'){
      const frame=stack.pop();
      if(!frame||wantValue&&(!frame.call||frame.start!==tokens.length))throw error();
      wantValue=false;
    }else if(raw===','){
      if(!stack.at(-1)?.call||wantValue)throw error();
      wantValue=true;
    }else if(raw==='%'){
      if(wantValue)throw error();
    }else if(/^[+*/^&=<>\-]/.test(raw)){
      if(wantValue&&raw!=='+'&&raw!=='-')throw error();
      wantValue=true;
    }else{
      if(!wantValue)throw error();
      if(/^[\p{L}_]/u.test(raw)){
        let next=end;
        while(next<input.length&&/\s/.test(input[next]))next++;
        if(input[next]==='('){
          const fn=upper.replace(/^_XLFN\./,'');
          if(!pivotScalarFunctions.has(fn))throw Error('The function '+raw+' is unavailable in calculated fields.');
          if(stack.length>=64)throw error();
          tokens.push(fn+'(');stack.push({call:true,start:tokens.length});
          at=next+1;continue;
        }
        if(upper!=='TRUE'&&upper!=='FALSE'){
          if(isA1Address(raw))throw Error('Use source field names instead of cell addresses. Quote a header such as '+pivotFieldName(raw)+'.');
          part={field:raw};
        }
      }else if(raw[0]==="'")part={field:raw.slice(1,-1).replaceAll("''","'")};
      wantValue=false;
    }
    tokens.push(part);at=end;
  }
  if(stack.length||wantValue)throw Error('Complete the expression and close all parentheses.');
  return tokens;
}
function renamePivotOperand(formula,oldName,newName){
  const key=oldName.toUpperCase();
  // Preserve strings and numeric constants, even if they look like fields.
  const tokens=pivotTokens(formula);
  if(!tokens.some(t=>t.field?.toUpperCase()===key))return formula;
  return tokens.map(t=>typeof t==='string'?t:pivotFieldName(t.field.toUpperCase()===key?newName:t.field)).join('');
}
function calculatedFields(headings,defs=[]){
  checkPivotCalculations(defs);
  const known=new Map(headings.map(h=>[h.toUpperCase(),h])),index=new Map();
  for(const def of defs){
    const key=def.name.toUpperCase();
    if(known.has(key))throw Error('A source column already uses the name '+def.name+'.');
    index.set(key,{...def,tokens:pivotTokens(def.formula)});
  }
  const pending=new Set();
  function expand(plan){
    if(plan.parts)return plan.parts;
    if(pending.has(plan))throw Error('Circular calculated field at '+plan.name+'.');
    pending.add(plan);
    const parts=[];
    for(const token of plan.tokens){
      if(typeof token==='string')parts.push(token);
      else{
        const key=token.field.toUpperCase();
        if(index.has(key))parts.push('(',...expand(index.get(key)),')');
        else if(known.has(key))parts.push({field:known.get(key)});
        else throw Error('Unknown field “'+token.field+'” in '+plan.name+'. Use a source column or another calculated field.');
      }
      if(parts.length>2048)throw Error('The expanded calculated field is too large.');
    }
    pending.delete(plan);
    plan.fields=[...new Set(parts.filter(p=>p.field).map(p=>p.field))];
    plan.parts=parts;
    return parts;
  }
  for(const plan of index.values())expand(plan);
  return index;
}
function calculatedExpression(plan,total){
  const sums=new Map();
  let expr='';
  for(const token of plan.parts){
    if(typeof token==='string')expr+=token;
    else{
      if(!sums.has(token.field))sums.set(token.field,total(token.field));
      expr+=sums.get(token.field);
    }
    if(expr.length>8191)throw Error('Simplify the calculated field or use fewer filters.');
  }
  // Excel stores a calculated comparison as a numeric 1 or 0.
  return '--('+expr+')';
}

// Reports can share a pivot cache only when common calculated field names
// have the same definition. Decide before serializing any pivotFields list,
// because its length must match the final set of cache fields.
function pivotCatalogs(){
  const sources=new Map(),result=new Map();
  for(const views of model.pivots||[])for(const view of views){
    const key=pivotSourceKey(view.source),defs=view.calculated||[];
    if(!sources.has(key))sources.set(key,[]);
    const catalogs=sources.get(key);
    let catalog=catalogs.find(map=>defs.every(def=>{
      const item=map.get(def.name.toUpperCase());
      return !item||item.formula===def.formula;
    }));
    if(!catalog){catalog=new Map();catalogs.push(catalog)}
    for(const def of defs)catalog.set(def.name.toUpperCase(),def);
    result.set(view,catalog);
  }
  return result;
}
function addCacheCalculations(cache,catalog){
  if(!catalog.size)return;
  const plans=calculatedFields(cache.columns.filter(c=>!c.group||c.database).map(c=>c.field),[...catalog.values()]);
  for(const [key,def] of plans){
    if(cache.lookup.has(key))throw Error('A group already uses the name '+def.name+'.');
    cache.lookup.set(key,cache.columns.length);
    cache.columns.push({field:def.name,formula:def.formula,format:def.format,items:[]});
  }
}
function readCacheCalculations(fields){
  const defs=fields.filter(f=>f.formula).map(f=>({name:f.field,formula:f.formula}));
  if(!defs.length)return [];
  const headers=fields.filter(f=>!f.formula&&!f.group).map(f=>f.field);
  // Base columns in a date group can themselves have a fieldGroup.
  for(const f of fields)if(!f.formula&&f.group&&!f.group.hasAttribute('base'))headers.push(f.field);
  calculatedFields(headers,defs);
  return defs;
}
