"use strict";
// This editor only rewrites address tokens and table metadata. Blood resolves
// the references, reads the cells and evaluates all expressions.
function tableAt(x=a.x,y=a.y,s=current()){
  return s?.tables?.find(t=>inRect(x,y,t.range));
}
function tableBody(t){
  const [l,top,r,last]=t.range;
  return [l,top+Number(t.header!==false),r,last-Number(!!t.totals)];
}
function tableByName(name,source=book){
  if(!name)return;
  const key=name.toUpperCase();
  for(const [i,s] of source.sheets.entries()){
    const table=s.tables?.find(t=>t.name.toUpperCase()===key);
    if(table)return {i,table};
  }
}
const escapeHeading=name=>name.replace(/['#@\[\]]/g,"'$&");
const unescapeHeading=name=>name.replace(/'(['#@\[\]])/g,'$1');
function rowHeading(name){
  const key=escapeHeading(name);
  return /^[\p{L}_][\p{L}\p{N}_]*$/u.test(name)?'[@'+key+']':'[@['+key+']]';
}
function bracketEnd(text,start){
  let depth=0;
  for(let j=start;j<text.length;j++){
    const c=text[j];
    if(c==="'"&&/['#@\[\]]/.test(text[j+1])){j++;continue}
    if(c==='[')depth++;
    if(c===']'&&!--depth)return j+1;
  }
  return -1;
}
// In a LAMBDA parameter list [rate] declares a local. The same text
// in its body may still be a table column, including inside a table row.
function optionalParameterStarts(text){
  if(!/\bLAMBDA\s*\(/i.test(text))return;
  const starts=new Set(),arg=/(\[[\p{L}_][\p{L}\p{M}\p{N}_.]*\]|[\p{L}_][\p{L}\p{M}\p{N}_.]*)\s*[,;]\s*/uy;
  for(const match of text.matchAll(/(?<![\p{L}\p{N}_.])LAMBDA\s*\(\s*/giu)){
    arg.lastIndex=match.index+match[0].length;
    let param;
    while((param=arg.exec(text)))if(param[1][0]==='[')starts.add(param.index);
  }
  return starts;
}
// Handle string literals, quoted sheet names and bracket escapes before
// looking for cell names. "A1" can also be a table heading.
function* structuredTokens(text,partial=false){
  if(!text.includes('['))return;
  const optional=optionalParameterStarts(text);
  const lex=/"(?:[^"]|"")*(?:"|$)|'(?:[^']|'')*'|\.\[|(?<![\p{L}\p{N}_.])(?:(\[\d+\]!)?([\p{L}_\\][\p{L}\p{N}_.\\]*))?\[/gu;
  let match;
  while((match=lex.exec(text))){
    if(!match[0].endsWith('['))continue;
    // A.[field name] is field access. Mask only the brackets in that
    // expression so a relative address can still move during a fill.
    const field=match[0].endsWith('.[');
    const start=field?lex.lastIndex-1:match.index,end=bracketEnd(text,lex.lastIndex-1);
    if(end<0){
      if(partial)yield {start,end:text.length,field,name:field?'':match[2]||'',external:match[1],spec:text.slice(lex.lastIndex-1),raw:text.slice(start),open:true};
      break;
    }
    // [1]Rates!A1 is a sheet-qualified address. [1]!Rates[Qty] is
    // one structured reference and must never bind to a local table.
    if(optional?.has(start)){lex.lastIndex=end;continue}
    const spec=text.slice(lex.lastIndex-1,end);
    if(match[2]||!/^\[\d+\]$/.test(spec)||!/^[\p{L}\p{N}_.]+!/u.test(text.slice(end)))
      yield {start,end,field,name:field?'':match[2]||'',external:match[1],spec,raw:text.slice(start,end)};
    lex.lastIndex=end;
  }
}
function mapStructured(text,replace,plain=x=>x,partial=false,maskFields=false){
  let from=0,out='';
  for(const item of structuredTokens(text,partial)){
    out+=plain(text.slice(from,item.start))+(item.field&&!maskFields?item.raw:(replace(item)??item.raw));
    from=item.end;
  }
  return out+plain(text.slice(from));
}
function maskedTables(text,partial=false){
  return text.includes('[')?mapStructured(text,({raw})=>' '.repeat(raw.length),undefined,partial,true):text;
}
function selectorTerms(spec){
  const terms=[],body=spec.slice(1,-1);
  let pos=0;
  if(body.startsWith('@')){terms.push({section:'#THIS ROW'});pos++}
  const add=(start,end)=>{
    const token=body.slice(start,end);
    if(token.startsWith('#'))terms.push({section:token.toUpperCase()});
    else terms.push({column:unescapeHeading(token),start:start+1,end:end+1});
  };
  if(!body.slice(pos).trimStart().startsWith('[')){
    if(body.length>pos)add(pos,body.length);
    return terms;
  }
  while(pos<body.length){
    const ch=body[pos];
    if(ch==='['){
      const end=bracketEnd(body,pos);
      if(end<0)return [];
      add(pos+1,end-1);pos=end;
    }else if(/[\s,:]/.test(ch))pos++;
    else return [];
  }
  return terms;
}
function structuredTarget(item,index,x,y){
  if(item.external||item.field)return;
  if(item.name)return tableByName(item.name);
  if(x==null||y==null)return;
  const table=tableAt(x,y,book.sheets[index]);
  if(table)return {i:index,table};
}
// Used for highlighting, navigation and Convert to range. This does not read
// a cached formula result. The source rectangle follows the column identities.
function tableReferenceRange(table,spec,y){
  const terms=selectorTerms(spec),sections=new Set(terms.map(t=>t.section).filter(Boolean));
  let [l,top,r,bottom]=tableBody(table);
  const ids=terms.filter(t=>t.column!=null).map(t=>table.columns.findIndex(c=>c.name.toUpperCase()===t.column.toUpperCase()));
  if(ids.length){
    if(ids.includes(-1))return;
    r=l+Math.max(...ids);l+=Math.min(...ids);
  }
  if(sections.has('#THIS ROW')){
    if(!Number.isInteger(y)||y<top||y>bottom)return;
    top=bottom=y;
  }else if(sections.has('#ALL')){
    top=table.range[1];bottom=table.range[3];
  }else{
    if(sections.has('#HEADERS')){
      if(table.header===false)return;
      top=table.range[1];
      if(!sections.has('#DATA'))bottom=top;
    }
    if(sections.has('#TOTALS')){
      if(!table.totals)return;
      bottom=table.range[3];
      if(!sections.has('#DATA'))top=bottom;
    }
  }
  if(top<=bottom)return [l,top,r,bottom];
}
function absoluteTableRange(range,tab,relativeRow){
  if(!range)return '#REF!';
  const [l,t,r,d]=range,addr=(x,y)=>'$'+col(x)+(relativeRow?'':'$')+(y+1);
  return (tab?quoteSheet(tab)+'!':'')+addr(l,t)+(l===r&&t===d?'':':'+addr(r,d));
}
function renameTableColumnToken(spec,oldName,nextName){
  const match=oldName.toUpperCase();
  const terms=selectorTerms(spec);
  if(spec.startsWith('[@')&&terms.length===2&&terms[1].column?.toUpperCase()===match)return rowHeading(nextName);
  let out=spec;
  for(const term of terms.reverse()){
    if(term.column?.toUpperCase()===match)out=out.slice(0,term.start)+escapeHeading(nextName)+out.slice(term.end);
  }
  return out;
}
// For a workbook-wide rename, deletion or conversion, visit each cell, named
// expression and calculated-column template in the same undo transaction.
function rewriteTable(table,mode,next,heading){
  const target=tableByName(table.name);
  if(!target)return;
  updateModelTable(table,mode,next,heading);
  updateSliceTable(table,mode,next,heading);
  for(const tab of book.sheets)for(const chart of tab.plots||[])if(chart.table===table.name){
    if(mode==='rename')chart.table=next;
    if(mode==='convert'||mode==='remove')delete chart.table;
  }
  for(const tab of book.sheets){
    if(mode==='column')for(const view of tab.pivotViews||[]){
      if(view.source.table===table.name)renamePivotField(view,heading,next);
    }
    const sources=[tab.pivot,...(tab.pivotViews||[]).map(v=>v.source)];
    for(const p of sources)if(p?.table===table.name){
      if(mode==='rename')p.table=next;
      if(mode==='convert'||mode==='remove'){
        p.range=[table.range[0],table.range[1],table.range[2],tableBody(table)[3]];
        delete p.table;
      }
    }
  }
  rewriteBook((v,i,x,y)=>{
    const value=inputText(v);
    if(!value.startsWith('='))return v;
    const bare=mode==='column'||mode==='removeColumn'?value:editReferences(value,({token})=>{
      if(token.call||token.local||token.sheet||token.Ident?.toUpperCase()!==table.name.toUpperCase())return;
      if(mode==='rename')return next;
      if(mode==='remove')return '#REF!';
      return absoluteTableRange(tableBody(table),i===target.i&&x!=null?null:book.sheets[target.i].name,false);
    });
    const refs=rewriteCubeArguments(bare,table,mode,next,heading);
    const updated=mode==='column'?renameEntityFields(refs,table,heading,next,i,x,y):refs;
    const result=mapStructured(updated,item=>{
      if(structuredTarget(item,i,x,y)?.table!==table)return;
      if(mode==='column')return item.name+renameTableColumnToken(item.spec,heading,next);
      if(mode==='removeColumn'){
        if(selectorTerms(item.spec).some(p=>p.column?.toUpperCase()===heading.toUpperCase()))return '#REF!';
        return;
      }
      if(mode==='remove')return '#REF!';
      if(mode==='rename')return item.name?next+item.spec:item.raw;
      if(/^\[#Entities\]$/i.test(item.spec))
        return tableEntityFormula(table,i===target.i&&x!=null?null:book.sheets[target.i].name);
      const range=tableReferenceRange(table,item.spec,y);
      return absoluteTableRange(range,i===target.i&&x!=null?null:book.sheets[target.i].name,
        selectorTerms(item.spec).some(p=>p.section==='#THIS ROW'));
    });
    return result===value?v:result;
  });
}
// The worksheet part must stand on its own for readers that do not
// infer a table from the current cell. Keep the table part's template
// unchanged, including references to other tables and literal strings.
function qualifyTableCells(input,table){
  if(!table||!input.includes('['))return input;
  const value=mapStructured(input,({external,name,raw})=>!external&&!name?table.name+raw:raw);
  return value.length<=8193?value:input;
}
// Excel stores the expanded spelling for a current-row specifier. Keep
// brackets opaque to the _xlfn name adapter, even for a heading like SORT().
function excelTableSelector({name,spec,raw,external=''}){
  name=external+name;
  if(!spec.startsWith('[@'))return raw;
  const label=spec.slice(2,-1);
  if(!label)return name+'[#This Row]';
  return name+'[[#This Row],'+(label.startsWith('[')?label:'['+label+']')+']';
}
function localTableSelector({name,spec,raw,external=''}){
  name=external+name;
  const m=/^\[\s*\[#This Row\]\s*,\s*(\[.*\])\s*\]$/is.exec(spec);
  if(!m)return raw;
  const terms=selectorTerms(spec);
  return name+(terms.length===2&&terms[1].column!=null?rowHeading(terms[1].column):'[@'+m[1]+']');
}
