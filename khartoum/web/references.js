"use strict";
// Editing understands address tokens, never the values of expressions.
// Ranges use inclusive, 1-based coordinates. Offsets count Unicode code points.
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
  const lex=/"(?:[^"]|"")*(?:"|$)|(?<![\p{L}\p{N}_.])(?:(?:'((?:[^']|'')+)'|([\p{L}\p{N}_.]+))!)?(\$?[a-z]{1,3}\$?[1-9]\d{0,6}(?::\$?[a-z]{1,3}\$?[1-9]\d{0,6})?|\$?[a-z]{1,3}:\$?[a-z]{1,3}|\$?[1-9]\d{0,6}:\$?[1-9]\d{0,6})(?![\p{L}\p{N}_.]|\s*\()|[a-z_][\w.]*/giu;
  let pos=0,offset=0;
  for(const m of text.matchAll(lex)){
    const raw=m[0];
    if(raw.startsWith('"'))continue;
    const start=offset+Array.from(text.slice(pos,m.index)).length;
    offset=start+Array.from(raw).length;
    pos=m.index+raw.length;
    const area=m[3];
    if(!area){
      tokens.push({start,end:offset,token:{Ident:raw},raw});
      continue;
    }
    const sheet=m[1]?.replaceAll("''","'")??m[2];
    const prefix=raw.slice(0,-area.length),[a,b]=area.split(':');
    const left=addressPart(a),right=b&&addressPart(b,true);
    if(!left||b&&!right)continue;
    const axes=/^\$?[a-z]+:/i.test(area)?'columns':/^\$?\d+:/.test(area)?'rows':'cells';
    const token=b?{Range:{sheet,left,right}}:{Reference:{sheet,...left}};
    tokens.push({start,end:offset,token,raw,prefix,axes});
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
    const replacement=visit(entry,parts,obj?.sheet);
    if(replacement===undefined)continue;
    const next=typeof replacement==='string'?replacement:
      parts.some(p=>addressString(p,axes)==='#REF!')?'#REF!':entry.prefix+parts.map(p=>addressString(p,axes)).join(':');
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
function renameReferences(value,old,name){
  return editReferences(value,({raw,prefix},parts,sheet)=>{
    if(sheet?.toLowerCase()!==old.toLowerCase())return;
    return name==null?'#REF!':quoteSheet(name)+'!'+raw.slice(prefix.length);
  });
}
function rewriteNamedReference(value,old,name,scope,from){
  if(scope!=null&&from!==scope)return value;
  return editReferences(value,({token})=>token.Ident?.toUpperCase()===old.toUpperCase()?name:undefined);
}
function cycleReference(formula,start,end){
  const a=Array.from(formula.slice(0,start)).length-1,b=Array.from(formula.slice(0,end)).length-1;
  let first,last;
  const rewritten=editReferences(formula,(entry,parts)=>{
    if(!parts.length||entry.end<a||entry.start>b)return;
    first=entry.start;last??=entry.end;
    for(const p of parts){
      const x=p.absolute_column,y=p.absolute_row;
      p.absolute_column=!x;p.absolute_row=x===y;
    }
    return true;
  });
  if(first==null)return [formula,start,end];
  const l=Array.from(formula).slice(0,first+1).join('').length;
  const r=Array.from(formula).slice(0,last+1).join('').length+rewritten.length-formula.length;
  return [rewritten,start===end?r:l,r];
}
function argumentAt(formula,cursor){
  const stack=[];
  for(const [token] of formula.slice(0,cursor).matchAll(/"(?:[^"]|"")*(?:"|$)|'(?:[^']|'')*(?:'|$)|[a-z_][\w.]*\s*\(|[(){},]/gi)){
    if(token.endsWith('(')||token==='{')stack.push([token.slice(0,-1).trim().toUpperCase(),1]);
    else if(token===')'||token==='}')stack.pop();
    else if(token===','&&stack.length)stack.at(-1)[1]++;
  }
  return stack.reverse().find(([name])=>name);
}

// Structural changes adjust absolute and relative references alike. Apply
// them to authored cells and defined names before recalculating the book.
function rewriteBook(transform){
  for(const [i,s] of book.sheets.entries()){
    for(const [x,y,v] of entries(s))if(/^[=+@]/.test(v))s.rows[y][x]=transform(v,i,x,y);
  }
  for(const n of book.names||[])n.formula=transform('='+n.formula,n.scope??book.index).slice(1);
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
  const [l,t,r,d]=bounds;
  rewriteBook((v,i,cx,cy)=>{
    const moved=i===dest&&cx>=x&&cx<=x+r-l&&cy>=y&&cy<=y+d-t;
    return editReferences(v,(entry,parts,name)=>{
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
  });
}
