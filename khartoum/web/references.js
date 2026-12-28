"use strict";
// Editing understands address tokens, never the values of expressions.
// Ranges use inclusive, 1-based coordinates. Offsets count Unicode code points.
function inputText(text) {
  if (text.startsWith("@")) return "=" + text.slice(1).replaceAll("...", ":");
  if (/^\+[A-Za-z$(]/.test(text)) return "=" + text.slice(1);
  return text;
}

const col = (x) =>
    x >= 26
      ? col(Math.floor(x / 26) - 1) + col(x % 26)
      : String.fromCharCode(65 + x);

function* formulaWords(value,aliases=null,reading=false){
  const text=maskedTables(value,!!aliases);
  const stack=[],bindings=new Map();
  const lex=/"(?:[^"]|"")*(?:"|$)|'(?:[^']|'')*(?:'|$)|\[[\p{L}_][\p{L}\p{M}\p{N}_.]*\]|(?<![\p{L}\p{N}_.$])[\p{L}_][\p{L}\p{M}\p{N}_.]*|[(){},]/gu;
  let nextCall='';
  function bind(frame,name){
    bindings.set(name,(bindings.get(name)||0)+1);frame.names.push(name);
  }
  function reduction(f){
    return f&&(f.vector||f.name==='GROUPBY'&&f.arg===2||f.name==='PIVOTBY'&&f.arg===3);
  }
  function callback(f){
    if(!f)return false;
    if(f.name==='MAP')return f.arg>=1;
    if(f.name==='BYROW'||f.name==='BYCOL')return f.arg===1;
    return f.arg===2&&(f.name==='REDUCE'||f.name==='SCAN'||f.name==='MAKEARRAY');
  }
  for(const token of text.matchAll(lex)){
    const raw=token[0],i=token.index,end=i+raw.length,f=stack.at(-1);
    const optional=raw[0]==='[',word=optional?raw.slice(1,-1):raw;
    if(word==='"'||word.startsWith('"')||word.startsWith("'"))continue;
    if(word==='('||word==='{'){
      const name=word==='('?nextCall:'';
      stack.push({name,start:end,arg:0,names:[],vector:reduction(f)&&(name==='HSTACK'||name==='VSTACK')});
      nextCall='';continue;
    }
    if(word===')'||word==='}'){
      for(const name of stack.pop()?.names||[])bindings.set(name,bindings.get(name)-1);
      continue;
    }
    if(word===','){
      if(f){
        if(f.pending&&f.arg%2===1){bind(f,f.pending);f.pending=''}
        f.arg++;f.start=end;
      }
      continue;
    }
    const name=word.toUpperCase(),after=value.slice(end).trimStart()[0];
    const call=after==='(';
    nextCall=call?(reading&&aliases?.get(name)||name):'';
    if(after==='!'||text[i-1]==='!')continue;
    const simple=f&&(after===','||after===')')&&!value.slice(f.start,i).trim();
    const declared=simple&&after===','&&(f.name==='LAMBDA'||f.name==='LET'&&f.arg%2===0);
    if(declared){
      if(f.name==='LET')f.pending=name;else bind(f,name);
    }
    const shadowed=!!(aliases&&!reading&&bindings.get(aliases.get(name)));
    yield {word,name,i,end,call,shadowed,optional,parameter:declared&&f.name==='LAMBDA',local:!!(declared||bindings.get(name)),reduce:simple&&reduction(f),callback:simple&&after===')'&&callback(f)};
  }
}

function position(addr) {
  const m = /^([A-Z]+)([1-9]\d*)$/.exec(addr);
  if (!m) throw Error("Invalid cell " + addr);
  return [
    [...m[1]].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1,
    Number(m[2]) - 1,
  ];
}
function isA1Address(v){
  const m=/^\$?([a-z]{1,3})\$?([1-9]\d{0,6})$/i.exec(v);
  return !!m&&position(m[1].toUpperCase()+m[2])[0]<maxCols&&+m[2]<=maxRows;
}
function quoteSheet(name){
  return /^[a-z_][\w.]*$/i.test(name)&&!isA1Address(name)?name:"'"+name.replaceAll("'","''")+"'";
}
function addressPart(v,last=false){
  const m=/^(\$?)([A-Z]{1,3})?(\$?)([1-9]\d{0,6})?$/i.exec(v);
  if(!m)return null;
  const column=m[2]?position(m[2].toUpperCase()+'1')[0]+1:last?maxCols:1;
  const row=m[4]?+m[4]:last?maxRows:1;
  if(column>maxCols||row>maxRows)return null;
  return {column,row,absolute_column:!m[2]||!!m[1],absolute_row:!m[4]||!!(m[2]?m[3]:m[1])};
}
function tokensOf(formula){
  if(!formula.startsWith('='))return [];
  const text=formula.slice(1),tokens=[];
  const lex=/"(?:[^"]|"")*(?:"|$)|(?<![\p{L}\p{N}_.])(?:('(?:[^']|'')+'|(?:\[\d+\])?[\p{L}\p{N}_.]+)(?::('(?:[^']|'')+'|[\p{L}\p{N}_.]+))?!)?(\$?[a-z]{1,3}\$?[1-9]\d{0,6}(?:\.?:\.?\$?[a-z]{1,3}\$?[1-9]\d{0,6})?|\$?[a-z]{1,3}\.?:\.?\$?[a-z]{1,3}|\$?[1-9]\d{0,6}\.?:\.?\$?[1-9]\d{0,6})(?![\p{L}\p{N}_]|\s*\()|(?<![\p{L}\p{N}_.\\])(?:('(?:[^']|'')+'|[\p{L}\p{N}_.]+)!)?([\p{L}_\\][\p{L}\p{N}_.\\]*)/giu;
  const locals=new Set();
  if(/\b(?:LET|LAMBDA)\s*\(/i.test(text)){
    for(const word of formulaWords(text))if(word.local)locals.add(word.i);
  }
  let pos=0,offset=0;
  for(const m of maskedTables(text).matchAll(lex)){
    const raw=m[0];
    if(raw.startsWith('"'))continue;
    const start=offset+Array.from(text.slice(pos,m.index)).length;
    offset=start+Array.from(raw).length;
    pos=m.index+raw.length;
    const area=m[3];
    const unquote=s=>s?.startsWith("'")?s.slice(1,-1).replaceAll("''","'"):s;
    if(!area){
      const prefix=m[4]?m[4]+'!':'',sheet=unquote(m[4]);
      const token={Ident:m[5],call:text.slice(pos).trimStart().startsWith('('),local:locals.has(m.index),sheet};
      tokens.push({start,end:offset,token,raw,prefix});
      continue;
    }
    const sheet=m[2]?unquote(m[1])+':'+unquote(m[2]):unquote(m[1]);
    const separator=area.match(/\.?:\.?/)?.[0]||':';
    const prefix=raw.slice(0,-area.length),[a,b]=area.split(separator);
    const left=addressPart(a),right=b&&addressPart(b,true);
    if(!left||b&&!right)continue;
    const axes=b&&/^\$?[a-z]+$/i.test(a)?'columns':b&&/^\$?\d+$/.test(a)?'rows':'cells';
    const token=b?{Range:{sheet,left,right}}:{Reference:{sheet,...left}};
    tokens.push({start,end:offset,token,raw,prefix,axes,separator});
  }
  return tokens;
}

function addressString(part,axes){
  const {column:x,row:y,absolute_column:cx,absolute_row:ry}=part;
  if(x<1||y<1||x>maxCols||y>maxRows)return '#REF!';
  return (axes==='rows'?'':(cx?'$':'')+col(x-1))+(axes==='columns'?'':(ry?'$':'')+y);
}
function editReferences(value,visit){
  const formula=inputText(value);
  if(!formula.startsWith('='))return value;
  const chars=Array.from(formula.slice(1));
  let changed=false;
  for(const entry of tokensOf(formula).reverse()){
    const {token,start,end,raw,axes}=entry;
    const obj=token.Range||token.Reference;
    const parts=obj?(token.Range?[obj.left,obj.right]:[obj]):[];
    const replacement=visit(entry,parts,obj?.sheet||token.sheet);
    if(replacement===undefined)continue;
    const next=typeof replacement==='string'?replacement:
      parts.some(p=>addressString(p,axes)==='#REF!')?'#REF!':entry.prefix+parts.map(p=>addressString(p,axes)).join(entry.separator);
    if(next===raw)continue;
    chars.splice(start,end-start,...Array.from(next));changed=true;
  }
  return changed?'='+chars.join(''):value;
}
function translated(value,dx,dy){
  if(!value||(!dx&&!dy)||!/^[@=+]/.test(value))return value;
  return editReferences(value,(entry,parts)=>{
    if(!parts.length)return;
    for(const p of parts){
      if(!p.absolute_column)p.column+=dx;
      if(!p.absolute_row)p.row+=dy;
    }
    return true;
  });
}
function spanPrefix(left,right){
  if(left===right)return quoteSheet(left)+'!';
  const full=left+':'+right;
  return quoteSheet(left)===left&&quoteSheet(right)===right?full+'!':"'"+full.replaceAll("'","''")+"'!";
}
function spanIndices(sheet,tabs){
  if(!sheet?.includes(':')||sheet.includes('['))return null;
  const pair=sheet.split(':').map(name=>tabs.findIndex(v=>v.toLowerCase()===name.toLowerCase()));
  return pair.length===2&&pair.every(i=>i>=0)?pair.sort((a,b)=>a-b):null;
}
function resizedSpan(raw,prefix,tabs,left,right){
  return right<left?'#REF!':spanPrefix(tabs[left],tabs[right])+raw.slice(prefix.length);
}
function adjustMovedEndpoint(value,tabs,from,to){
  if(!value?.includes(':')||!value.includes('!'))return value;
  return editReferences(value,({raw,prefix},parts,sheet)=>{
    const span=spanIndices(sheet,tabs);
    if(!span||span[0]===span[1])return;
    const [l,r]=span;
    // Crossing the opposite endpoint leaves the adjacent tab in charge.
    if(from===l&&to>=r)return resizedSpan(raw,prefix,tabs,l+1,r);
    if(from===r&&to<=l)return resizedSpan(raw,prefix,tabs,l,r-1);
  });
}
function renameReferences(value,old,name,tabs=[]){
  const same=s=>s?.toLowerCase()===old.toLowerCase();
  return editReferences(value,({raw,prefix},parts,sheet)=>{
    if(same(sheet))return name==null?'#REF!':quoteSheet(name)+'!'+raw.slice(prefix.length);
    if(!sheet?.includes(':')||sheet.includes('['))return;
    const labels=sheet.split(':');
    if(labels.length!==2||!labels.some(same))return;
    if(name!=null)return spanPrefix(...labels.map(s=>same(s)?name:s)) + raw.slice(prefix.length);
    const span=spanIndices(sheet,tabs);
    if(!span)return '#REF!';
    const [l,r]=span;
    return resizedSpan(raw,prefix,tabs,l+Number(same(tabs[l])),r-Number(same(tabs[r])));
  });
}
function rewriteNamedReference(value,old,name,scope,from,data=model){
  const key=old.toUpperCase();
  return editReferences(value,({token,prefix})=>{
    if(token.local||token.Ident?.toUpperCase()!==key)return;
    if(token.sheet){
      if(scope==null||data.tabs[scope].toUpperCase()!==token.sheet.toUpperCase())return;
    }else if(scope!=null){
      if(from!==scope)return;
    }else if(from!=null&&data.names.some(n=>n.scope===from&&n.name.toUpperCase()===key))return;
    return prefix+name;
  });
}
function cycleReference(formula,start,end){
  const a=Array.from(formula.slice(0,start)).length-1,b=Array.from(formula.slice(0,end)).length-1;
  let first,last;
  const rewritten=editReferences(formula,(entry,parts)=>{
    if(!parts.length||entry.end<a||entry.start>b)return;
    first=entry.start;last??=entry.end;
    for(const p of parts){
      const x=p.absolute_column,y=p.absolute_row;
      if(entry.axes==='rows')p.absolute_row=!y;
      else if(entry.axes==='columns')p.absolute_column=!x;
      else{p.absolute_column=!x;p.absolute_row=x===y}
    }
    return true;
  });
  if(first==null)return [formula,start,end];
  const l=Array.from(formula).slice(0,first+1).join('').length;
  const r=Array.from(formula).slice(0,last+1).join('').length+rewritten.length-formula.length;
  return [rewritten,start===end?r:l,r];
}
function argumentAt(formula,cursor){
  if(book.formulaSyntax||book.formulaLanguage){
    const frame=functionFrames(formula.slice(0,cursor)).reverse().find(f=>f.close==null);
    if(frame)return [frame.name,frame.commas.length+1];
    return;
  }
  const stack=[];
  for(const [token] of maskedTables(formula.slice(0,cursor),true).matchAll(/"(?:[^"]|"")*(?:"|$)|'(?:[^']|'')*(?:'|$)|[a-z_][\w.]*\s*\(|[(){},]/gi)){
    if(token.endsWith('(')||token==='{')stack.push([token.slice(0,-1).trim().toUpperCase(),1]);
    else if(token===')'||token==='}')stack.pop();
    else if(token===','&&stack.length)stack.at(-1)[1]++;
  }
  return stack.reverse().find(([name])=>name);
}

// Structural changes adjust absolute and relative references alike. Apply
// them to authored cells and defined names before recalculating the book.
function* auxiliaryFormulas(includeSheets=false){
  // Entire-sheet inputs follow tab renames and removal. A row edit at A1
  // must not turn a whole worksheet into a dangling cell reference.
  for(const entry of transformSources())if(entry.source.ref&&(includeSheets||entry.source.kind!=='sheet'))yield {...entry,field:'ref',implicit:true};
  for(const [i,s] of book.sheets.entries()){
    for(const t of s.tables||[]){
      const [l,top]=tableBody(t);
      for(const [j,c] of t.columns.entries()){
        if(c.formula)yield {source:c,field:'formula',i,x:l+j,y:top,title:t.name+'['+c.name+']'};
        if(c.totalFormula)yield {source:c,field:'totalFormula',i,x:l+j,y:t.range[3],title:t.name+' · '+c.name+' total'};
      }
    }
    if(s.advanced)for(const field of ['list','criteria','extract'])if(s.advanced[field])
      yield {source:s.advanced,field,i,title:s.name+' · advanced filter',implicit:true};
    for(const item of [...(s.shapes||[]),...(s.drawings||[])])if(item.hyperlink?.type==='Internal')
      yield {source:item.hyperlink,field:'location',i,x:item.x,y:item.y,title:s.name+' · '+(item.name||item.alt),implicit:true};
    for(const source of s.shapes||[])if(source.link)
      yield {source,field:'link',i,x:source.x,y:source.y,title:s.name+' · '+source.name,implicit:true};
    for(const source of s.controls||[])for(const field of ['link','items'])if(source[field])
      yield {source,field,i,x:source.x,y:source.y,title:s.name+' · '+source.name,implicit:true};
    for(const source of s.consolidation?.ranges||[])yield {source,field:'ref',i,title:s.name+' · consolidation',implicit:true};
    for(const chart of s.plots||[])for(const source of chart.analysis||[]){
      if(source?.errors==='cust')for(const field of ['plus','minus'])if(source[field])
        yield {source,field,i,title:s.name+' · chart error bars',implicit:true};
    }
    for(const group of s.sparklines||[]){
      if(group.dates)yield {source:group,field:'dates',i,title:s.name+' · sparkline dates',implicit:true};
      for(const item of group.series){
        const [x,y]=position(item.address);
        yield {source:item,field:'data',i,x,y,title:s.name+'!'+item.address+' · sparkline',implicit:true};
      }
    }
    for(const {rule,range:[x,y]} of s.rules||[]){
      for(const source of conditionLimits(rule))if(source?.Formula)
        yield {source,field:'Formula',i,x,y,title:s.name+'!'+ref(x,y)+' · threshold',implicit:true};
      for(const field of ['formula','formula2'])if(typeof rule[field]==='string')
        yield {source:rule,field,i,x,y,title:s.name+'!'+ref(x,y)+' · condition',implicit:true};
    }
    for(const source of s.validations||[]){
      const [x,y]=source.range;
      const fields=source.kind==='range'?['source']:['predicate','firstFormula','secondFormula'];
      for(const field of fields)if(source[field])yield {source,field,i,x,y,
        title:s.name+'!'+ref(x,y)+(field==='source'?' · dropdown':' · validation'),implicit:!source[field].startsWith('=')};
    }
  }
}
function* workbookFormulas(){
  for(const [i,s] of book.sheets.entries()){
    for(const [x,y,v] of entries(s))if(/^[=+@]/.test(v))yield {source:s.rows[y],field:x,i,x,y};
  }
  yield* auxiliaryFormulas();
  for(const n of book.names||[])yield {source:n,field:'formula',i:n.scope??book.index,title:n.name,implicit:true};
}
function rewriteBook(transform,records=workbookFormulas()){
  for(const {source,field,i,x,y,implicit} of records){
    const v=implicit?'='+source[field]:source[field];
    const next=transform(v,i,x,y);
    if(next===v)continue;
    if(field==='source'&&next==='=#REF!')
      throw Error('Remove the dependent dropdown before deleting its source.');
    source[field]=implicit?next.slice(1):next;
  }
}
function shiftReferences(target,horizontal,shiftedRange){
  rewriteBook((v,i)=>editReferences(v,(entry,parts,name)=>{
    if(!parts.length||(name?name.toLowerCase()!==book.sheets[target].name.toLowerCase():i!==target))return;
    if(entry.axes===(horizontal?'rows':'columns'))return;
    const left=parts[0],right=parts.at(-1);
    const bounds=shiftedRange([Math.min(left.column,right.column)-1,Math.min(left.row,right.row)-1,
      Math.max(left.column,right.column)-1,Math.max(left.row,right.row)-1]);
    if(!bounds)return '#REF!';
    const axis=horizontal?'column':'row',j=horizontal?0:1,reverse=left[axis]>right[axis];
    left[axis]=bounds[reverse?j+2:j]+1;
    right[axis]=bounds[reverse?j:j+2]+1;
    return true;
  }));
}
function moveReferences(source,bounds,dest,x,y){
  rewriteBook(movedReferenceText(source,bounds,dest,x,y));
}
function movedReferenceText(source,bounds,dest,x,y,inspect=null){
  const [l,t,r,d]=bounds;
  return (v,i,cx,cy)=>{
    const moved=i===dest&&cx>=x&&cx<=x+r-l&&cy>=y&&cy<=y+d-t;
    return editReferences(v,(entry,parts,name)=>{
      if(inspect)inspect(entry,parts,name,i);
      if(!parts.length)return;
      const original=name?book.sheets.findIndex(s=>s.name.toLowerCase()===name.toLowerCase()):moved?source:i;
      if(original!==source)return;
      if(parts.every(p=>inRect(p.column-1,p.row-1,bounds))){
        for(const p of parts){p.column+=x-l;p.row+=y-t}
        if(source!==dest)entry.prefix=i===dest?'':quoteSheet(book.sheets[dest].name)+'!';
        return true;
      }
      if(moved&&!name&&source!==dest)return quoteSheet(book.sheets[source].name)+'!'+entry.raw;
    });
  };
}
