"use strict";
// Arrows use a separate read index. The incremental calculator can drop its
// index for volatile formulas and arrays, but these reads still matter here.
let tracer,traceIndex;
function traceReads(){
  if(traceIndex?.model===model&&traceIndex?.book===book)return traceIndex;
  const graph=new DependencyIndex(),keys=[],seen=new Set();
  let clipped=false;
  const add=(owner,start,end)=>{
    const key=owner+'/'+start+'/'+end;
    if(seen.has(key))return;
    if(seen.size>=500000){clipped=true;return}
    if(!graph.reads.has(owner))keys.push(owner);
    seen.add(key);graph.add(owner,start,end);
  };
  const stored=model.dependencies;
  if(stored){
    for(const [owner,pairs] of stored.reads)
      for(let j=0;j<pairs.length;j+=2)add(owner,pairs[j],pairs[j+1]);
  }else for(const e of auditRequest('*')){
    if(e.type===20)add(e.id,e.width,e.height);
    else if(e.type===29)clipped=true;
  }
  // Also include dormant branches. A literal reference in IF is part of
  // the formula even when no value from that branch was needed this pass.
  for(const [i,cells] of model.inputs.entries()){
    for(const [key,text] of cells){
      if(!text.startsWith('=')||!/[A-Za-z_$']/i.test(text))continue;
      const owner=i*tabStride+key;
      if(graph.reads.has(owner)&&!/(?:IF|CHOOSE|SWITCH|INDIRECT|OFFSET|INDEX|LOOKUP|LAMBDA|LET|ISREF|FORMULATEXT|ROW|COLUMN|ADDRESS|CELL)\w*\s*\(/i.test(text))continue;
      for(const {i:sheet,range:[l,t,r,d]} of directReferences(text,i,key%maxCols,Math.floor(key/maxCols))){
        if(l>=0&&t>=0&&r<maxCols&&d<maxRows)add(owner,auditId(sheet,l,t),auditId(sheet,r,d));
      }
    }
    for(const [key,v] of model.results[i].cells){
      if(v.type===16&&!graph.reads.has(i*tabStride+key))keys.push(i*tabStride+key);
      if(v.array?.DynamicChild||v.array?.ArrayChild){
        const [row,column]=v.array.DynamicChild||v.array.ArrayChild;
        const origin=auditId(i,column-1,row-1);
        add(i*tabStride+key,origin,origin);
      }
    }
  }
  keys.sort((a,b)=>a-b);
  return traceIndex={graph,keys,clipped,model,book};
}
function traceUsers(graph,id){
  const owners=new Set(graph.singles.get(id)||[]),x=id%maxCols;
  for(const edges of [graph.bands.get(Math.floor(id/524288)),graph.long.get(Math.floor(id/tabStride))]){
    if(edges)for(const {owner,first,last} of edges)
      if(id>=first&&id<=last&&x>=first%maxCols&&x<=last%maxCols)owners.add(owner);
  }
  return owners;
}
function traceIsError(id){
  const i=Math.floor(id/tabStride);
  return model.results[i]?.cells.get(id%tabStride)?.type===16;
}
function traceAvailable(id){
  const {s,x,y}=auditPoint(id);
  return !s.hidden&&!concealedCell(s,x,y);
}
function traceLevels(start,direction,levels,allowed=null,visibleRange=null){
  const {graph,keys,clipped}=traceReads(),used=new Set([start]),edges=[];
  let layer=[start],cut=clipped,deepest=0,examined=0;
  outer: for(let depth=1;depth<=levels&&layer.length;depth++){
    const queue=[];
    for(const id of layer){
      if(edges.length>=1000||examined>250000){cut=true;break outer}
      const record=(owner,first,last,link)=>{
        if(allowed&&(!allowed(owner)||!allowed(first)||!allowed(last))){cut=true;return}
        if(!traceAvailable(owner))return;
        edges.push({owner,first,last,link,depth,bad:traceIsError(owner)||traceIsError(first)});
        deepest=depth;
      };
      const visit=cell=>{
        if(allowed&&!allowed(cell)){cut=true;return}
        if(!used.has(cell)){used.add(cell);queue.push(cell)}
      };
      if(direction==='dependents'){
        for(const owner of traceUsers(graph,id)){
          if(edges.length>=1000){cut=true;break outer}
          if(!traceAvailable(owner))continue;
          record(owner,id,id,owner);visit(owner);
        }
      }else{
        const pairs=graph.reads.get(id)||[];
        if(!traceAvailable(id))continue;
        for(let j=0;j<pairs.length;j+=2){
          if(edges.length>=1000){cut=true;break outer}
          const first=pairs[j],last=pairs[j+1];
          if(visibleRange&&!visibleRange(first,last)){cut=true;continue}
          if(direction!=='error')record(id,first,last,first);
          if(first===last){
            if(direction==='error'){
              if(!traceIsError(first))continue;
              record(id,first,last,first);
            }
            visit(first);
          }else{
            // Expand only formulas inside the referenced rectangle. Never
            // allocate a cell for each row in a whole-column reference.
            for(let n=lowerBound(keys,first);n<keys.length&&keys[n]<=last;n++){
              if(++examined>250000||edges.length>=1000){cut=true;break outer}
              const key=keys[n],x=key%maxCols;
              if(x<first%maxCols||x>last%maxCols)continue;
              if(direction==='error'){
                if(!traceIsError(key))continue;
                record(id,key,key,key);
              }
              visit(key);
            }
          }
        }
      }
    }
    layer=queue;
  }
  return {edges,cut,deepest};
}
function clearArrows(){tracer?.close()}
function traceCell(direction,origin=auditId()){
  if(!traceAvailable(origin))throw Error('Choose a visible cell to trace.');
  if(direction==='error'&&!traceIsError(origin))throw Error('Select a cell with an error first.');
  if(tracer?.start===origin&&tracer.direction===direction){tracer.more();return}
  clearArrows();
  const title=direction==='error'?'Trace error':direction==='precedents'?'Trace precedents':'Trace dependents';
  const t=sheetTool(title,'trace-tool',()=>{$('trace-arrows')?.remove();tracer=null});
  tracer=t;t.start=origin;t.direction=direction;
  const start=auditPoint(origin);
  const head=action(start.s.name+'!'+start.addr,()=>jumpAuditCell(origin),'trace-origin');
  const more=action('Next level',()=>t.more(),'primary','Plus');
  const less=button('Remove last level','Minus',()=>{if(levels>1){levels--;refresh()}else clearArrows()});
  const list=element('div','trace-list'),info=element('small');
  t.content.append(group(head,flexSpace(),less,more),list,group(info,flexSpace(),action('Remove arrows',clearArrows)));
  let levels=direction==='error'?32:1;
  t.more=()=>{
    if(levels>=32)return;
    levels++;refresh();
  };
  function refresh(){
    const {edges,cut,deepest}=traceLevels(origin,direction,levels);
    t.edges=edges;t.expand();
    list.replaceChildren();
    if(!deepest){
      list.append(element('small','watch-empty',direction==='error'?'The error originates here.':'No '+direction+' found.'));
    }
    for(const edge of edges.slice(0,160)){
      const {owner,first,last,bad,link,depth}=edge;
      const from=auditPoint(first),to=auditPoint(owner),target=auditPoint(link);
      const same=to.i===from.i;
      const label=from.addr+(first===last?'':':'+auditPoint(last).addr);
      const path=(same?'':from.s.name+'!')+label+' → '+(same?'':to.s.name+'!')+to.addr;
      const jump=button('Go to '+target.label,'',()=>{
        if(link!==first||first===last)jumpAuditCell(link);
        else{goTo(target.label+':'+auditPoint(last).addr);focusGrid()}
      });
      jump.disabled=!!target.s.hidden||!selectableCell(target.s,target.x,target.y);
      jump.className=bad?'fault':'';
      const value=target.s.hidden?'Hidden':first!==last&&link===first?'Range':model.getFormattedCellValue(target.i,target.y+1,target.x+1);
      jump.append(element('small','',depth),element('span','',path),element('strong','',value));
      list.append(jump);
    }
    const atEnd=levels>deepest;
    if(deepest&&levels>deepest&&direction!=='error')levels=deepest;
    info.textContent=(cut||edges.length>160?'First '+Math.min(edges.length,160)+' of ':'')+edges.length+' link'+(edges.length===1?'':'s')+' · '+deepest+' level'+(deepest===1?'':'s');
    more.disabled=direction==='error'||!deepest||levels>=32||cut||atEnd;
    t.fit();drawTraceArrows();
  }
  try{refresh()}catch(e){clearArrows();throw e}
}
