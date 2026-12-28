"use strict";
// All examples and guesses are plain text. Preserve leading zeroes, dates,
// plus signs and even strings starting with "=" without evaluating them.
function flashText(x,y){
  const cell=model.getCell(book.index,y+1,x+1);
  if(!cell||cell.type===16||cell.rich?.picture)return '';
  const st=styleAt(x,y);
  return cell.type===1?renderedValue(cell.formatted,+cell.text,st):cell.text;
}
function flashDefaults(){
  requireRectangle();
  const selection=rect(),[x,y,last,bottom]=selection,only=x===last;
  let target=last,range=only?regionAround(x,y):selection.slice();
  let [l,t,r,d]=range;
  const table=tableAt(x,y);
  if(only&&table?.totals)d--;
  if(!only)r--;
  else{
    if(l===r){
      if(target)l--;else r++;
    }else if(target===r)r--;
    else if(target===l)l++;
    if(y!==bottom){t=y;d=bottom}
  }
  if(r-l>=16){
    if(target>l+8)l=Math.max(l,target-8);
    r=Math.min(r,l+15);
  }
  let header=false;
  if(d>t){
    const title=flashText(target,t),h=flashText(l,t);
    const label=/(?:^|\s)(?:name|names|code|account|surname|company|city|id|initials|address|zip|phone|number|e-?mail|description|date|contact|product|country|employee|customer|amount|client|value|text|title|location|price|domain|username)$/i;
    const styled=styleAt(l,t).bold||styleAt(target,t).bold;
    header=table&&table.range[1]===t?table.header!==false:!!(styled||label.test(h)||label.test(title)||
      title&&flashText(target,t+1)&&d>t+1&&model.getCellType(book.index,t+1,l+1)===2&&model.getCellType(book.index,t+2,l+1)===1);
  }
  return {source:selectionAddress([l,t,r,Math.max(t,d)]),target:col(target),header};
}
function flashInput(source,to,header){
  const area=sourceArea(source),[l,t,r,d]=area.range;
  if(area.i!==book.index)throw Error('Choose a range on the current sheet.');
  const column=to.trim().replaceAll('$','').toUpperCase();
  if(!/^[A-Z]{1,3}$/.test(column)||!isA1Address(column+'1'))throw Error('Enter one destination column, such as D.');
  const target=position(column+'1')[0],ids=[];
  for(let x=l;x<=r;x++)if(x!==target)ids.push(x);
  if(!ids.length||d===t&&header)throw Error('Choose source cells in a different column from the examples.');
  if(ids.length>16||d-t+1-Number(header)>50000||ids.length*(d-t+1-Number(header))>blockLimit)
    throw Error('Select up to 16 source columns, 50,000 data rows and 250,000 input cells.');
  const lines=[],input={width:ids.length,cells:[],answers:[]},s=current();
  for(let y=t+Number(header);y<=d;y++){
    if(gridState.y.hidden(y))continue;
    const value=raw(target,y),cell=model.getCell(book.index,y+1,target+1);
    if(inputText(value).startsWith('=')||concealedCell(s,target,y)||cell?.type===16||!value&&cell||
      mergeAt(target,y)||s.pictures?.[ref(target,y)]||pivotAt(target,y)||whatIfAt(target,y)||sparkAt(target,y))continue;
    if(!value&&!editableCell(s,target,y))continue;
    const fields=ids.map(x=>flashText(x,y));
    if(!fields.some(v=>v.trim()))continue;
    const answer=flashText(target,y);
    if(value&&!answer)continue;
    lines.push({y,fields,answer});
    input.cells.push(...fields);input.answers.push(answer);
  }
  if(!lines.length)throw Error('No eligible rows. Check the ranges, filter and sheet protection.');
  if(lines.every(row=>row.answer))throw Error('Choose a destination column with some empty cells.');
  return {target,ids,lines,input};
}
function flashLabel(p,ids){
  const from=col(ids[p.field]),n=p.slot<0?(p.slot===-1?'last':Math.abs(p.slot)+' from end'):p.slot===1?'first':String(p.slot);
  if(p.kind==='literal')return '“'+p.text+'”';
  const terms={whole:'',letters:' · letters '+n,words:' · word '+n,numbers:' · number '+n,digits:' · digits',
    compact:' · remove spaces',initials:' · initials',pad:' · '+p.length+' digits',
    before:' · before “'+p.text+'”',after:' · after “'+p.text+'”',
    slice:p.offset?' · characters '+(p.offset+1)+'–'+(p.offset+p.length):' · '+n+' '+p.length+' characters'};
  const mode={UPPER:'uppercase',LOWER:'lowercase',PROPER:'title case',first:'lowercase initial',First:'initial',FIRST:'capital initial'};
  return from+(terms[p.kind]||'')+(p.mode?' · '+mode[p.mode]:'');
}
function applyFlashFill(plan){
  const {target,edits}=plan,s=current();
  if(plan.owner!==s||plan.revision!==storageState.latest)throw Error('The sheet changed. Preview the examples again.');
  writeCells(()=>{
    for(const {y,value} of edits){
      if(raw(target,y)||model.getCell(book.index,y+1,target+1))throw Error('The selection changed. Preview the examples again.');
      set(target,y,"'"+value);
    }
  });
  selectRect([target,edits[0].y,target,edits.at(-1).y],true);
  notice('Filled '+edits.length.toLocaleString('en-US')+' cell'+(edits.length===1?'':'s')+' · Undo to remove');
}
