"use strict";
// Store canonical A1 formulas. Only the editor, formula view, name box
// and FORMULATEXT use the selected reference notation. A relative offset
// is always based on the edited cell, even while visiting another sheet.
function relativeComponent(letter,value,fixed,origin){
  if(fixed)return letter+value;
  const delta=value-origin-1;
  return delta?letter+'['+delta+']':letter;
}
function r1c1Part(p,axes,x,y){
  const row=relativeComponent('R',p.row,p.absolute_row,y);
  const column=relativeComponent('C',p.column,p.absolute_column,x);
  return axes==='rows'?row:axes==='columns'?column:row+column;
}
function formulaR1C1(raw,x,y){
  const formula=inputText(raw);
  if(!formula.startsWith('='))return raw;
  return editReferences(formula,(entry,parts)=>{
    if(!parts.length)return;
    const refs=parts.map(p=>r1c1Part(p,entry.axes,x,y));
    if(entry.axes!=='cells'&&entry.separator===':'&&refs[0]===refs[1])refs.pop();
    return entry.prefix+refs.join(entry.separator);
  });
}
function editorFormula(raw,x=a.x,y=a.y){
  return localFormula(book.r1c1?formulaR1C1(raw,x,y):raw);
}
function displayedSource(x,y,s=current()){
  const value=cellSource(x,y,s);
  if(value.startsWith("'")&&typeAsText(x,y,s))return value.slice(1);
  return editorFormula(showEntryNumber(value),x,y);
}
function displayedAddress([x,y,r,d]=rect()){
  if(!book.r1c1)return selectionAddress([x,y,r,d]);
  const start='R'+(y+1)+'C'+(x+1);
  return x===r&&y===d?start:start+':R'+(d+1)+'C'+(r+1);
}
function toggleR1C1(){
  change(()=>{if(book.r1c1)delete book.r1c1;else book.r1c1=true});
  notice(book.r1c1?'R1C1 references · RC[-1] means one column to the left.':'A1 references');
}
const r1c1Number=String.raw`(?:\[[+-]?\d+\]|\d+)?`;
const r1c1Word='(?:R'+r1c1Number+'(?:C'+r1c1Number+')?|C'+r1c1Number+')';
const r1c1Sheet=String.raw`(?:'(?:[^']|'')+'|(?:\[\d+\])?[\p{L}\p{N}_.\\]+)`;
const r1c1Lex=new RegExp([
  String.raw`"(?:[^"]|"")*(?:"|$)`,
  String.raw`(?<![\p{L}\p{N}_.\\])`+r1c1Sheet+'(?::'+r1c1Sheet+')?!',
  String.raw`'(?:[^']|'')*(?:'|$)|\[`,
  String.raw`(?<![\p{L}\p{N}_.$\\])`+'('+r1c1Word+')(?:('+String.raw`\.?:\.?`+')('+r1c1Word+'))?'+String.raw`(?![\p{L}\p{N}_\\\[\]!]|\s*\()`
].join('|'),'giu');
function r1c1Address(word,x,y){
  const m=/^(?:R(\[[+-]?\d+\]|\d*))?(?:C(\[[+-]?\d+\]|\d*))?$/i.exec(word);
  if(!m||!word)return;
  const absolute=v=>v!=null&&v!==''&&!v.startsWith('[');
  const position=(token,origin)=>absolute(token)?Number(token):origin+1+(token?Number(token.slice(1,-1)):0);
  const axes=m[1]==null?'columns':m[2]==null?'rows':'cells';
  const p={row:position(m[1],y),column:position(m[2],x),absolute_row:absolute(m[1]),absolute_column:absolute(m[2])};
  return {axes,p};
}
function* r1c1Tokens(input,x,y){
  const lex=new RegExp(r1c1Lex);
  const locals=new Set();
  if(/\b(?:LET|LAMBDA)\s*\(/i.test(input))
    for(const word of formulaWords(input))if(word.local)locals.add(word.i);
  let match;
  while((match=lex.exec(input))){
    if(match[0]==='['){
      const end=bracketEnd(input,match.index);
      if(end<0)break;
      lex.lastIndex=end;
      continue;
    }
    if(!match[1]||locals.has(match.index))continue;
    const first=r1c1Address(match[1],x,y);
    const last=match[3]&&r1c1Address(match[3],x,y);
    if(!first||last&&last.axes!==first.axes)continue;
    const parts=last?[first.p,last.p]:[first.p];
    yield {start:match.index,end:lex.lastIndex,axes:first.axes,parts,separator:match[2]||':'};
  }
}
function canonicalFormula(value,x,y,r1c1=book.r1c1,fromEditor=true){
  if(fromEditor)value=workbookFormula(value,book,formulaHome?.index??book.index);
  if(!r1c1)return value;
  const text=inputText(value);
  if(!text.startsWith('=')||!/[rc]/i.test(text))return value;
  let out='',from=0;
  for(const {start,end,axes,parts,separator} of r1c1Tokens(text,x,y)){
    const addresses=parts.map(p=>addressString(p,axes));
    if(axes!=='cells'&&parts.length===1)addresses.push(addresses[0]);
    out+=text.slice(from,start)+(addresses.includes('#REF!')?'#REF!':addresses.join(separator));
    from=end;
  }
  return from?out+text.slice(from):value;
}
// Multiple-area selections use the concrete data rectangle for each
// section. A single row or column range keeps its full worksheet bounds.
function navigationBand(value,single=false){
  const j=value.lastIndexOf('!')+1,band=value.slice(j).toUpperCase().replaceAll('$','');
  if(!/^(?:[A-Z]{1,3}:[A-Z]{1,3}|[1-9]\d{0,6}:[1-9]\d{0,6})$/.test(band))return value;
  const sheetName=j?value.slice(0,j-1).replace(/^'|'$/g,'').replaceAll("''","'").toLowerCase():'';
  const s=j?book.sheets.find(s=>s.name.toLowerCase()===sheetName):current();
  if(!s)throw Error('Unknown worksheet.');
  const extent=usedBounds(s),visible=s===current();
  const [left,right]=band.split(':'),p=addressPart(left),q=addressPart(right);
  if(!p||!q)throw Error('That reference falls outside the worksheet.');
  if(single){
    if(s.hidden)throw Error('Unhide that sheet first.');
    if(!visible)switchTo(book.sheets.indexOf(s));
    const axis=/^\d/.test(left)?'y':'x',key=axis==='y'?'row':'column';
    selectBand(axis,p[key]-1,q[key]-1,{x:0,y:0},true);
    return null;
  }
  const x=Math.max(extent.x,visible?gridState.columns.at(-1)||0:0);
  const y=Math.max(extent.y,visible?gridState.lines.at(-1)||0:0);
  return value.slice(0,j)+ref(p.column-1,p.row-1)+':'+
    (/^\d/.test(left)?ref(x,q.row-1):ref(q.column-1,y));
}
function goToInput(value){
  const text=value.trim();
  const addresses=areaAddresses(text);
  const parts=addresses.map(area=>{
    const converted=canonicalFormula('='+area,a.x,a.y).slice(1);
    if(converted.includes('#REF!'))throw Error('That reference falls outside the worksheet.');
    return navigationBand(converted,addresses.length===1);
  });
  if(parts[0]!=null)return goTo(parts.join(','));
}
function editorReference(value){
  const anchor=formulaHome?.a||a;
  return editorFormula('='+value,anchor.x,anchor.y).slice(1);
}
function cycleEditorReference(text,start,end,anchor=formulaHome?.a||a){
  if(!book.r1c1)return cycleReference(text,start,end);
  const {x,y}=anchor;
  let next='',from=0,l,r;
  for(const item of r1c1Tokens(text,x,y)){
    if(item.end<start||item.start>end)continue;
    next+=text.slice(from,item.start);
    l??=next.length;
    for(const part of item.parts){
      if(item.axes==='cells'){
        const col=part.absolute_column,row=part.absolute_row;
        part.absolute_column=!col;
        part.absolute_row=col===row;
      }else if(item.axes==='columns')part.absolute_column=!part.absolute_column;
      else part.absolute_row=!part.absolute_row;
    }
    next+=item.parts.map(p=>r1c1Part(p,item.axes,x,y)).join(item.separator);
    from=item.end;r=next.length;
  }
  return from?[next+text.slice(from),start===end?r:l,r]:[text,start,end];
}
