'use strict';
// An identical formula string need not use identical addresses. For each
// comparison graph, remember the meaning of every allowed name and table
// selector. Repeat the check for the alternate expression before any swap.
// Neither names nor headings are part of an agent reply.
function changeBindings(scope){
  const keys=new Map(),names=new Set();
  const tab=i=>book.sheets[i].name.toLowerCase();
  function bind(key,value){
    const id=JSON.stringify(key),meaning=JSON.stringify(value);
    agentRequire(keys.size<16384||keys.has(id),changeSizeError);
    agentRequire(!keys.has(id)||keys.get(id)===meaning,changeGraphError);
    keys.set(id,meaning);
  }
  function named(point,token){
    if(token.local||token.call||!token.Ident)return;
    const {i}=point,prefix=token.sheet?quoteSheet(token.sheet)+'!':'';
    const item=lookupDefinition(prefix+token.Ident,i);
    if(!item)return;
    agentRequire(!item.hidden&&!tableByName(token.Ident)&&item.formula.length<=1024,changeGraphError);
    if(item.scope!=null)scope.sheetId(book.sheets[item.scope].name);
    const source=item.formula.trim().replace(/^=/,'').trim();
    const parts=tokensOf('='+source);
    const first=parts[0],addr=first?.token.Reference||first?.token.Range;
    // Only an explicitly qualified, absolute A1 rectangle. A relative
    // name, expression, constant or second name needs a separate proof.
    agentRequire(parts.length===1&&first.raw===source&&first.axes==='cells'&&first.separator===':'&&
      addr?.sheet&&!/[:\[\]]/.test(addr.sheet),changeGraphError);
    const a=addr.left||addr,b=addr.right||addr;
    agentRequire(a.absolute_column&&a.absolute_row&&b.absolute_column&&b.absolute_row,changeGraphError);
    const target=scope.sheetId(addr.sheet);
    names.add(item);
    // directReferences visits a bounded set of named declarations.
    agentRequire(names.size<=128,changeSizeError);
    bind(['name',tab(i),prefix.toLowerCase(),token.Ident.toUpperCase()],
      [item.scope==null?null:tab(item.scope),tab(target),a.column,a.row,b.column,b.row]);
    return item;
  }
  function tables(point,formula){
    const {i,x,y}=point;
    let count=0;
    for(const part of structuredTokens(formula)){
      const target=structuredTarget(part,i,x,y);
      agentRequire(target&&!part.external&&!part.field,changeGraphError);
      const range=tableReferenceRange(target.table,part.spec,y);
      agentRequire(range,changeGraphError);
      const [l,,r]=range,top=target.table.range[1];
      agentRequire(scope.visibleRange(auditId(target.i,l,top),auditId(target.i,r,top)),changeScopeError);
      bind(['column',tab(i),x,y,part.raw],[tab(target.i),target.table.name.toUpperCase(),...range,top]);
      count++;
    }
    return count;
  }
  return {keys,named,tables};
}
function sameChangeBindings(left,right){
  if(left.size!==right.size)return false;
  for(const [name,value] of left)if(right.get(name)!==value)return false;
  return true;
}
