"use strict";
// Moving a block changes coordinates along one axis only within the
// selected rows or columns. A reference straddling that strip remains
// rectangular. An indivisible object must fit or stay outside the edit.
function cellShiftSpan(horizontal,bounds,remove,through=horizontal?maxCols-1:maxRows-1){
  const j=horizontal?0:1,k=1-j,lo=bounds[k],hi=bounds[k+2],start=bounds[j],end=bounds[j+2];
  // A record deletion stops at the list boundary. A normal cell
  // shift has the full worksheet as its destination.
  const strip=horizontal?[start,lo,through,hi]:[lo,start,hi,through];
  const contains=range=>range[k]>=lo&&range[k+2]<=hi&&range[j+2]<=through;
  const touches=range=>overlap(strip,range);
  const moves=(x,y)=>inRect(x,y,strip);
  const s=current();
  const intact=(range,label)=>{
    if(touches(range)&&!contains(range))
      throw Error('That shift would split '+label+' at '+selectionAddress(range)+'. Choose the whole block or move it first.');
  };
  for(const range of fixedArrays(s))intact(range,'an array');
  for(const range of s.merges||[])intact(range,'a merged cell');
  for(const t of s.tables||[])intact(t.range,'a table');
  if(s.autoFilter)intact(s.autoFilter,'a filter');
  if(s.query&&touches([0,0,s.query.width-1,s.query.height-1]))
    throw Error('Unlink the query in Data before moving cells inside its result.');
  for(const p of s.whatIf||[])intact(p.range,'a data table');
  for(const p of sheetPivots(s))intact(p.filterOnly?[...pivotPageArea(p).slice(0,3),p.range[3]]:p.range,'a PivotTable');
  for(const other of book.sheets){
    if(other.pivot?.sheet===s.name)intact(other.pivot.range,'a pivot source');
    for(const p of other.pivotViews||[])if(p.source.sheet===s.name)intact(p.source.range,'a pivot source');
  }
  // Rules can split. Retain their original coordinate origins until the
  // relative formulas have been translated to the surviving pieces.
  function pieces(range,shift){
    if(!touches(range)||range[j+2]>through)return [{source:range,range}];
    const rows=[];
    const segment=(left,right,moving)=>{
      if(right<left)return;
      const original=range.slice();
      original[k]=left;original[k+2]=right;
      const next=moving?shift(original):original.slice();
      if(!next)return;
      if(moving&&remove&&original[j]>=start&&original[j]<=end)original[j]=end+1;
      rows.push({source:original,range:next});
    };
    segment(range[k],Math.min(range[k+2],lo-1),false);
    segment(Math.max(range[k],lo),Math.min(range[k+2],hi),true);
    segment(Math.max(range[k],hi+1),range[k+2],false);
    return rows;
  }
  return {contains,touches,moves,pieces};
}
function shiftCellRules(s,span,shift){
  const fragments=range=>span?span.pieces(range,shift):[{source:range,range:shift(range)}].filter(v=>v.range);
  if(s.validations)s.validations=s.validations.flatMap(entry=>fragments(entry.range).map(({range,source})=>{
    const next=source===entry.range?{...entry}:movedValidation(entry,source);
    next.range=range;
    return next;
  }));
  if(s.rules)s.rules=s.rules.flatMap(entry=>{
    const parts=conditionalAreas(entry).flatMap(fragments);
    if(!parts.length)return [];
    const copy=parts[0].source===entry.range?entry:movedCondition(entry,[parts[0].source]);
    const [range,...also]=parts.map(p=>p.range);
    return [{rule:copy.rule,range,...(also.length?{also}:{})}];
  });
  if(s.ignoredErrors)s.ignoredErrors=s.ignoredErrors.flatMap(item=>
    fragments(item.range).map(({range})=>({...item,range})));
}
function shiftCells(direction,remove=false){
  requireRectangle();
  const horizontal=direction==='x'||direction==='column';
  const [l,t,r,d]=rect(),count=horizontal?r-l+1:d-t+1;
  if(count>50000)throw Error('Select at most 50,000 rows or columns at once.');
  shiftGrid(horizontal?'column':'row',remove,count,direction==='x'||direction==='y');
  clipboard=null;
  selectRect([l,t,r,d]);
}
function shiftCellDialog(remove=false){
  requireUnprotected(current());
  requireRectangle();
  if(activeBand())return shiftBand(remove);
  const bounds=rect(),[l,t,r,d]=bounds;
  let choice=r-l>d-t?'y':'x';
  const action=remove?'Delete':'Insert';
  const ui=panel(action+' cells',action,()=>shiftCells(choice,remove));
  ui.dialog.classList.add('shift-dialog');
  const title=element('div','shift-target');
  title.append(element('b','',displayedAddress(bounds)),element('span','',(d-t+1)+(d===t?' row × ':' rows × ')+(r-l+1)+(r===l?' column':' columns')));
  const options=element('div','shift-choices');
  options.setAttribute('role','radiogroup');
  options.setAttribute('aria-label','Movement');
  const preview=element('div','shift-preview');
  const description=element('small','shift-caption');
  description.setAttribute('aria-live','polite');
  const controls=new Map();
  function refresh(){
    const horizontal=choice==='x'||choice==='column',whole=choice==='row'||choice==='column';
    const count=horizontal?r-l+1:d-t+1;
    const unit=horizontal?'column':'row',dir=horizontal?(remove?'left':'right'):(remove?'up':'down');
    const target=whole?'the whole sheet':horizontal?(t===d?'row '+(t+1):'rows '+(t+1)+'–'+(d+1)):
      (l===r?'column '+col(l):'columns '+col(l)+'–'+col(r));
    const amount=count+' '+unit+(count===1?'':'s');
    description.textContent='Move cells '+dir+' by '+amount+' in '+target+'. References follow moved cells.';
    const table=element('table');
    const fromX=Math.max(0,Math.min(maxCols-5,l-1)),fromY=Math.max(0,Math.min(maxRows-5,t-1));
    const head=table.createTHead().insertRow();
    head.append(element('th'));
    for(let x=fromX;x<fromX+5;x++)head.append(element('th','',book.r1c1?String(x+1):col(x)));
    const body=table.createTBody();
    for(let y=fromY;y<fromY+5;y++){
      const row=body.insertRow();
      row.append(element('th','',String(y+1)));
      for(let x=fromX;x<fromX+5;x++){
        const move=horizontal?x>=l&&(whole||y>=t&&y<=d):y>=t&&(whole||x>=l&&x<=r);
        const empty=move&&!remove&&(horizontal?x<=r:y<=d);
        const delta=move?(remove?count:-count):0;
        const sx=x+(horizontal?delta:0),sy=y+(horizontal?0:delta);
        const value=empty||sx>=maxCols||sy>=maxRows?'':valueAt(sx,sy);
        const td=row.insertCell();
        td.textContent=value;td.title=value;
        if(move)td.className=empty?'inserted':'shifted';
      }
    }
    preview.replaceChildren(table);
  }
  for(const [value,text] of [['x',remove?'Shift cells left':'Shift cells right'],
    ['y',remove?'Shift cells up':'Shift cells down'],['row','Entire row'],['column','Entire column']]){
    const label=element('label'),input=element('input');
    input.type='radio';input.name='direction';input.value=value;input.checked=value===choice;
    input.onchange=()=>{choice=value;refresh()};
    controls.set(value,input);label.append(input,text);options.append(label);
  }
  ui.content.append(title,options,element('div','caption','Preview before recalculation'),preview,description);
  refresh();ui.open(controls.get(choice));
}
