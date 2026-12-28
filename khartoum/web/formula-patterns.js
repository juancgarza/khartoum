'use strict';
// Convert visible A1 references to relative templates in memory. The
// Blood scanner receives a small integer grid with no source strings.
function formulaPatternGrid(i,area,axis,visible,calc=model){
  const [l,t,r,d]=area,width=r-l+1,height=d-t+1,size=width*height,s=book.sheets[i];
  if(size<1||size>50000)throw Error('Scan a rectangle of 1 to 50,000 cells.');
  const codes=new Array(size).fill(0),ids=new Map(),source=calc.inputs[i];
  let formulas=0,examined=0,chars=0,matchingPairs=0;
  const coords=id=>[l+id%width,t+Math.floor(id/width)];
  const keyAt=id=>cellKey(t+Math.floor(id/width)+1,l+id%width+1);
  const raw=id=>source.get(keyAt(id))||'';
  for(let id=0;id<size;id++){
    const [x,y]=coords(id);
    if(!visible(i,x,y)||calc.getCellArrayStructure(i,y+1,x+1)!=='SingleCell'||pivotAt(x,y,i)||
        s.merges?.some(a=>inRect(x,y,a))||s.whatIf?.some(a=>inRect(x,y,whatIfBody(a)))||
        s.pictures?.[ref(x,y)]||ignoredIssue(s,x,y,'formula')||ignoredIssue(s,x,y,'calculatedColumn'))continue;
    const table=tableAt(x,y,s);
    if(table&&!inRect(x,y,tableBody(table)))continue;
    const text=raw(id);
    if(!text)codes[id]=1;
    else if(!text.startsWith('=')){
      const type=calc.results[i].cells.get(keyAt(id))?.type;
      if(type!==1&&type!==4)continue; // labels, notes and section headings break runs
      codes[id]=2;
    }else{
      chars+=text.length;
      if(chars>8*1024*1024)throw Error('Scan a smaller range with fewer formula characters.');
      const pattern=formulaR1C1(text,x,y);
      if(!ids.has(pattern))ids.set(pattern,ids.size+3);
      codes[id]=ids.get(pattern);formulas++;
      if(axis!=='down'&&x>l&&codes[id]===codes[id-1])matchingPairs++;
      if(axis!=='across'&&y>t&&codes[id]===codes[id-width])matchingPairs++;
    }
    examined++;
  }
  const {memory,blood_alloc,blood_free,formula_patterns:calculate_workbook}=engine;
  const hits=JSON.parse(runBloodWorkbook({memory,blood_alloc,blood_free,calculate_workbook},
    JSON.stringify({width,height,codes,axis}),0));
  const counts={missing:0,constant:0,inconsistent:0,conflicts:0};
  const findings=hits.map(({cell,above,below,left,right})=>{
    const [x,y]=coords(cell);
    const kind=codes[cell]===1?'missing':codes[cell]===2?'constant':'inconsistent';
    counts[kind]++;
    const pairs=[];
    if(above!==below)pairs.push([above,below]);
    if(left!==right)pairs.push([left,right]);
    const conflict=pairs.length===2&&codes[above]!==codes[left];
    if(conflict)counts.conflicts++;
    return {i,x,y,cell,kind,conflict,pairs};
  });
  // Check the translation from both sides independently. A relative
  // template match is evidence, never a formula supplied by the caller.
  function candidate(row){
    const {x,y,cell,pairs,conflict}=row;
    if(conflict)return '';
    let formula='';
    for(const index of pairs.flat()){
      const [cx,cy]=coords(index);
      const next=translated(raw(index),x-cx,y-cy);
      if(!next.startsWith('=')||next.includes('#REF!')||next===raw(cell)||formula&&next!==formula)return '';
      formula=next;
    }
    return formula;
  }
  return {i,area,axis,matchingPairs,examined,skipped:size-examined,formulas,counts,findings,coords,raw,candidate};
}
