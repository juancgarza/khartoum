"use strict";
// A separate, style-only snapshot keeps a user's copied formulas and the
// system clipboard intact. Conditional rules tile with the source pattern.
let formatBrush=null,brushDrag=false;
function stopPainter(){
  formatBrush=null;brushDrag=false;
  grid.classList.remove('painting');
  const button=$('formatPainter');
  button?.classList.remove('on','repeat');
  button?.setAttribute('aria-pressed','false');
}
function startPainter(repeat=false){
  if(formatBrush&&!repeat){stopPainter();focusGrid();return}
  if(!formatBrush){
    requireRectangle();
    const range=rect(),[l,t,r,d]=range;
    safeArea(...range);
    const rules=clipboardRules(current(),range),cells=[],filtered=activeFilters().length;
    for(let y=t;y<=d;y++){
      if(filtered&&gridState.y.hidden(y))continue;
      const row=[];
      for(let x=l;x<=r;x++){
        const c={x,y,style:structuredClone(styleAt(x,y))};
        rules?.(c);delete c.validation;
        row.push(c);
      }
      cells.push(row);
    }
    if(!cells.length)throw Error('Select visible source cells.');
    formatBrush={cells,range};
  }
  formatBrush.repeat=repeat;
  const button=$('formatPainter');
  button.classList.add('on');button.classList.toggle('repeat',repeat);
  button.setAttribute('aria-pressed','true');
  grid.classList.add('painting');
  notice('Format Painter · '+selectionAddress(formatBrush.range)+(repeat?' · Select destinations, then press Esc':' · Select a destination or press Esc'));
  focusGrid();
}
function paintFormats(){
  brushDrag=false;
  if(!formatBrush)return;
  const p=pasteOptions('formats'),s=current();
  requireAction(s,'formatCells');
  let items=[],dest;
  if(!activeAreas()&&!activeBlock()&&a.x===b.x&&a.y===b.y){
    ({items,dest}=pasteTargets(p,formatBrush,false));
  }else{
    const {cells}=formatBrush,rows=new Map(),l=activeAreas()?.bounds[0]??rect()[0];
    visibleArea((x,y)=>{
      if(!rows.has(y))rows.set(y,rows.size);
      items.push({x,y,c:cells[rows.get(y)%cells.length][(x-l)%cells[0].length]});
    });
  }
  changeSheets(()=>{
    requireAction(current(),'formatCells');
    if(!sheetProtected(current()))pasteRules(items,'conditions');
    for(const {x,y,c} of items)pasteStyle(x,y,c,p);
  },false);
  if(dest)selectRect(dest);
  if(!formatBrush.repeat)stopPainter();
  focusGrid();
}
function installPainter(){
  const b=tool('formatPainter','Format Painter','PaintRoller',()=>startPainter());
  $('redo').after(b);
  b.setAttribute('aria-pressed','false');
  b.title='Format Painter · Double-click for multiple destinations';
  b.onclick=e=>attempt(()=>startPainter(e.detail===2));
}
