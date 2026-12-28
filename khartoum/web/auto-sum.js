'use strict';
const autoSumCodes={SUM:109,AVERAGE:101,COUNT:102,MIN:105,MAX:104};
function autoSumMenu(el){
  popup(el,[...Object.keys(autoSumCodes).map(name=>[name,()=>autoSum(name)]),
    ['Sum entire selection',()=>autoSum('SUM',true),'Sigma'],
    ['More functions…',showFunctions,'SquareFunction']]);
}
function autoSumEmpty(x,y,i=book.index){
  const s=book.sheets[i];
  return !s.rows[y]?.[x]&&!model.getCell(i,y+1,x+1)&&!sparkAt(x,y,s);
}
function autoSumNumber(x,y){
  const type=model.getCellType(book.index,y+1,x+1);
  return type===1||type===16;
}
function autoSumTarget(x,y,i=book.index){
  const s=book.sheets[i],id=ref(x,y);
  if(!autoSumEmpty(x,y,i)||s.merges?.some(area=>inRect(x,y,area))||s.pictures?.[id]||pivotAt(x,y,i))
    throw Error('Leave '+s.name+'!'+id+' empty for AutoSum.');
  if(typeAsText(x,y,s))throw Error('Change '+id+' from Text to General before inserting a formula.');
  requireWritable(s,x,y);
}
function filteredInRange(filtered,t,d){
  if(filtered.size<d-t){
    for(const y of filtered)if(y>=t&&y<=d)return true;
  }else for(let y=t;y<=d;y++)if(filtered.has(y))return true;
  return false;
}
function autoSumExpression(op,range,down){
  const [l,t,r,d]=range;
  const table=down&&tableAt(l,t);
  const body=table&&tableBody(table);
  const field=table&&l===r&&body[1]===t&&body[3]===d&&!groupedSheets().length;
  const address=field?table.name+'['+escapeHeading(table.columns[l-body[0]].name)+']':selectionAddress(range);
  const filtered=model.filteredRows[book.index];
  const visible=down&&(field||filtered?.size&&filteredInRange(filtered,t,d));
  return visible?'=SUBTOTAL('+autoSumCodes[op]+','+address+')':'='+op+'('+address+')';
}
// Walk backwards from the empty destination. A blank, text label or edge
// ends the run. If both directions are plausible, prefer the column.
function autoSumAdjacent(x,y,op,down){
  const before=down?y:x;
  const pos=n=>down?[x,n]:[n,y];
  if(!before)return;
  const table=down&&tableAt(x,y-1);
  if(table&&tableBody(table)[3]===y-1){
    const top=tableBody(table)[1];
    for(let row=top;row<y;row++)if(autoSumNumber(x,row))return autoSumExpression(op,[x,top,x,y-1],true);
  }
  let start=before;
  while(start&&autoSumNumber(...pos(start-1)))start--;
  if(start===before)return;
  const area=[...pos(start),...pos(before-1)];
  if(op==='SUM'){
    // Sum adjacent groups by their separate totals. Only recognize a
    // contiguous, same-axis SUM ending immediately before each total.
    let n=before-1;
    const refs=[];
    while(n>=start){
      const [u,v]=pos(n),match=inputText(raw(u,v)).match(/^=SUM\(\$?([A-Z]+)\$?([1-9]\d*):\$?([A-Z]+)\$?([1-9]\d*)\)$/i);
      if(!match)break;
      const [a,b,c,d]=rangeOf(match[1]+match[2]+':'+match[3]+match[4]);
      if(down?a!==x||c!==x||d!==n-1:b!==y||d!==y||c!==n-1)break;
      refs.push(ref(u,v));n=(down?b:a)-1;
    }
    if(refs.length){
      if(n>=start)refs.push(selectionAddress([...pos(start),...pos(n)]));
      if(refs.length>255)throw Error('Choose up to 255 subtotal ranges at a time.');
      return '=SUM('+refs.reverse().join(',')+')';
    }
  }
  return autoSumExpression(op,area,down);
}
function autoSumBlock(op,box){
  let [l,t,r,d]=box;
  const items=[],width=r-l+1,height=d-t+1;
  const put=(x,y,formula)=>{if(formula)items.push({x,y,formula})};
  const blankRow=y=>seq(r-l+1).every(i=>autoSumEmpty(l+i,y));
  const blankCol=x=>seq(d-t+1).every(i=>autoSumEmpty(x,t+i));
  if(height===1&&blankRow(t)){
    for(let x=l;x<=r;x++)put(x,t,autoSumAdjacent(x,t,op,true));
  }else if(width===1&&blankCol(l)){
    for(let y=t;y<=d;y++)put(l,y,autoSumAdjacent(l,y,op,false));
  }else{
    // A blank edge inside the selection reserves it for output. With no
    // reserved edge use the row below, or the cell to the right of one row.
    const bottom=height>1&&blankRow(d),side=width>1&&blankCol(r);
    const down=bottom||!side&&height>1,across=side||height===1;
    if(bottom)d--;
    if(side)r--;
    if(down&&d===maxRows-1||across&&r===maxCols-1)throw Error('Leave room for the totals inside the worksheet.');
    if(down)for(let x=l;x<=r;x++){
      let first=t;
      while(first<=d&&!autoSumNumber(x,first))first++;
      if(first<=d)put(x,d+1,autoSumExpression(op,[x,first,x,d],true));
    }
    if(across)for(let y=t;y<=d;y++){
      let first=l;
      while(first<=r&&!autoSumNumber(first,y))first++;
      if(first<=r)put(r+1,y,autoSumExpression(op,[first,y,r,y],false));
    }
    if(down&&across&&items.length){
      const firstX=items.find(item=>item.y===d+1)?.x,firstY=items.find(item=>item.x===r+1)?.y;
      if(firstX!=null&&firstY!=null)put(r+1,d+1,autoSumExpression(op,[firstX,firstY,r,d],true));
    }
  }
  if(!items.length)throw Error('Select numbers or the blank cells immediately below or to their right.');
  return items;
}
function autoSum(op='SUM',combined=false){
  requireRectangle();
  if(current().chartSheet||activeBand())throw Error('Choose cells in a worksheet to use AutoSum.');
  const area=rect(),[l,t,r,d]=area;
  safeArea(...area);
  const group=groupedSheets(),targets=group.length?group:[book.index];
  if(combined){
    if(d===maxRows-1)throw Error('Leave a row below the selection.');
    for(const i of targets)autoSumTarget(l,d+1,i);
    select(l,d+1);startEdit('='+op+'('+selectionAddress(area)+')');
    return;
  }
  if(l===r&&t===d){
    for(const i of targets)autoSumTarget(l,t,i);
    const proposal=autoSumAdjacent(l,t,op,true)||autoSumAdjacent(l,t,op,false);
    startEdit(proposal||'='+op+'(');
    if(proposal&&!edit.hidden){
      const from=edit.value.indexOf(proposal.startsWith('=SUBTOTAL')?',':'(')+1;
      edit.setSelectionRange(from,edit.value.length-1);
      updateEditor(edit);
    }
    return;
  }
  const entries=autoSumBlock(op,area);
  for(const i of targets)for(const {x,y} of entries)autoSumTarget(x,y,i);
  editSheets(()=>{for(const {x,y,formula} of entries)set(x,y,formula)});
  const first=entries[0],last=entries.at(-1);
  if(entries.every(e=>e.x===first.x)||entries.every(e=>e.y===first.y))
    selectRect([first.x,first.y,last.x,last.y],true);
  else{selectRect(area);revealCell(last.x,last.y)}
  focusGrid();
  const count=entries.length*targets.length;
  notice('AutoSum added '+count.toLocaleString('en-US')+(count===1?' formula.':' formulas.'));
}
