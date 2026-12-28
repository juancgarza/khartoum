'use strict';
let spillWindow=null;
const spillEdges=[];
// Only draw the perimeter visible in the virtual grid. Never visit an
// offscreen cell or extend the scroll area to fit a rejected result.
function paintSpill(){
  for(const edge of spillEdges)edge.remove();
  spillEdges.length=0;
  const pin=spillWindow?.origin;
  const x=pin?.i===book.index?pin.x:a.x,y=pin?.i===book.index?pin.y:a.y;
  const extent=spillExtent(book.index,x,y);
  if(!extent?.area||extent.cells===1||model.pendingCalculation?.size||concealedCell(current(),x,y))return;
  const [l,t,r,d]=extent.area,base=book.index*tabStride;
  if(!agentScope().visibleRange(base+t*maxCols+l,base+Math.min(d,maxRows-1)*maxCols+Math.min(r,maxCols-1)))return;
  const blocked=!['spilling','fixed'].includes(extent.state);
  drawSpillEdges([l,t,r,d],blocked?' is-blocked':'');
  if(spillWindow?.proposed)drawSpillEdges(spillWindow.proposed,' is-proposed');
}
function drawSpillEdges([l,t,r,d],kind){
  const {byRow,byColumn}=gridState;
  for(const [row,tr] of byRow){
    if(row<t||row>d)continue;
    for(const [col,j] of byColumn){
      if(col<l||col>r||row!==t&&row!==d&&col!==l&&col!==r)continue;
      const td=tr.cells[j],edge=element('i','spill-edge'+kind);
      edge.setAttribute('aria-hidden','true');
      edge.style.borderWidth=[row===t?2:0,col===r?2:0,row===d?2:0,col===l?2:0].map(v=>v+'px').join(' ');
      td.append(edge);spillEdges.push(edge);
    }
  }
}
function spillMap(info){
  const {shape:{area:[l,t],columns,rows},items,summary}=info;
  if(columns>14||rows>12||columns*rows<2)return null;
  const grid=element('div','spill-map');
  grid.style.setProperty('--across',columns);
  grid.setAttribute('aria-hidden','true');
  const cells=Array.from({length:rows*columns},()=>element('i',''));
  cells[0].classList.add('is-origin');
  for(const item of items){
    const [x,y,r,d]=rangeOf(item.range.slice(item.range.lastIndexOf('!')+1));
    for(let j=Math.max(y,t);j<=Math.min(d,t+rows-1);j++){
      for(let i=Math.max(x,l);i<=Math.min(r,l+columns-1);i++){
        cells[(j-t)*columns+i-l].classList.add(item.kind==='value'||item.kind==='formula'?'is-cell':'is-structure');
      }
    }
  }
  grid.classList.toggle('is-filled',summary.state==='spilling'||summary.state==='fixed');
  grid.append(...cells);return grid;
}
function inspectSpill(){
  if(spillWindow){spillWindow.inspect();return}
  const w=spillWindow=sheetTool('Inspect spill','spill-window',()=>{
    w.move?.cancel();spillWindow=null;paintSpill();
  });
  let offset=0,target,source;
  function inspect(){
    source=book;target={i:book.index,x:a.x,y:a.y,s:current()};
    offset=0;w.expand();w.refresh();
  }
  function focus(x,y){
    requireCurrent();select(x,y);focusGrid();
  }
  function requireCurrent(){
    agentRequire(book===source&&target.s===current()&&target.i===book.index,'Select a result on the current sheet and inspect it again.');
    agentRequire(!model.pendingCalculation?.size,'Recalculate pending formulas before inspecting a spill.');
  }
  function display(info){
    const {summary,items,shape,occupied}=info;
    const {state,range,origin}=summary,{i,x,y,area}=shape;
    w.origin={i,x,y};
    const hero=element('div','spill-hero'),copy=element('div','spill-info');
    const badge=element('strong','spill-state',{spilling:'Spilling',fixed:'Fixed array',blocked:'Blocked',edge:'Grid edge',capacity:'Size limit',unknown:'Check formula'}[state]);
    if(!['spilling','fixed'].includes(state))badge.classList.add('fault');
    const badgeRow=group(badge,element('span','spill-origin',origin));
    copy.append(badgeRow,element('code','spill-range',range?selectionAddress(area):ref(x,y)),
      element('span','spill-title',spillHeadline({...summary,total:items.length})));
    hero.append(copy);
    if(area){
      const map=spillMap(info);
      if(map)hero.append(map);
    }
    w.content.append(hero,element('p','spill-note',summary.note));
    const controls=group(action('Go to formula',()=>focus(x,y),'outline','Crosshair'));
    if(area&&shape.cells<=250000&&state!=='edge'){
      controls.append(action('Select range',()=>{
        requireCurrent();selectRect(area,true);focusGrid();
      },'outline','Grid2X2'));
    }
    if(occupied.size){
      const label=summary.structures?'Select occupied cells':'Select obstructing cells';
      const selectAll=action(label,()=>{
        requireCurrent();selectAreas(occupied,occupied.values().next().value);focusGrid();
        notice(occupied.size+' occupied cell'+(occupied.size===1?'':'s')+' selected. No values changed.');
      },'outline','ListChecks');
      selectAll.title='Select entered values and formulas only. Tables, merges and other arrays stay out of the selection.';
      controls.prepend(selectAll);
    }
    if(items.length){
      const size=5;
      offset=Math.min(offset,Math.floor((items.length-1)/size)*size);
      const list=element('div','spill-list');
      for(const item of items.slice(offset,offset+size)){
        const where=item.range.slice(item.range.lastIndexOf('!')+1);
        const kind=spillKinds[item.kind];
        const link=action(where,()=>{
          const [u,v]=position(item.address.slice(item.address.lastIndexOf('!')+1));focus(u,v);
        },'outline');
        link.setAttribute('aria-label','Go to '+where+' · '+kind);
        const dot=element('i','spill-key'+(item.kind==='value'||item.kind==='formula'?' occupied':''));
        dot.setAttribute('aria-hidden','true');
        list.append(group(dot,link,element('span','',kind)));
      }
      w.content.append(list);
      if(items.length>size){
        const prev=action('Previous',()=>{offset-=size;w.refresh()},'outline','ChevronLeft');
        const next=action('Next',()=>{offset+=size;w.refresh()},'outline','ChevronRight');
        prev.disabled=!offset;next.disabled=offset+size>=items.length;
        w.content.append(group(prev,element('small','',offset+1+'–'+Math.min(items.length,offset+size)+' of '+items.length),next));
      }
      if(summary.structures&&occupied.size)w.content.append(element('small','spill-note','Select occupied cells leaves tables, merges and other arrays out of the selection.'));
    }
    if((state==='blocked'||state==='edge')&&shape.cells<=blockLimit&&
      spillSite(agentScope(),i,[x,y,x,y],false)&&!current().arrayTargets?.[ref(x,y)]){
      controls.prepend(action('Move formula…',()=>reviewSpillMove(w,info,requireCurrent),'primary','ArrowRight'));
    }
    w.content.append(controls);
    if(state==='unknown'||state==='blocked')controls.append(action('Trace issues…',()=>{
      focus(x,y);w.close();agentWorkbench('issues');
    },'outline','ListTree'));
  }
  w.inspect=inspect;
  w.refresh=()=>{
    w.move?.cancel();w.move=null;w.proposed=null;
    w.content.replaceChildren();w.origin=null;w.content.scrollTop=0;
    if(source!==book){w.close();return}
    try{
      requireCurrent();
      display(spillInspection(agentScope(),agentAddress(target.i,target.x,target.y)));
    }catch(error){
      w.content.replaceChildren(element('p','spill-note',error instanceof WorkbookToolError?error.message:'Select an array or a #SPILL! result.'));
    }
    w.content.append(group(action('Inspect selection',inspect,'outline','RefreshCw'),flexSpace(),element('small','spill-muted','Inspection only')));
    paintSpill();w.fit();
  };
  inspect();
}
