'use strict';
// The evaluator owns both successful and obstructed extents. A consumer
// that happens to return #SPILL! has no extent of its own.
function spillExtent(i,x,y){
  const cell=(x,y)=>model.results[i]?.cells.get(y*maxCols+x);
  const hit=cell(x,y),owner=hit?.array?.DynamicChild||hit?.array?.ArrayChild;
  if(owner){x=owner[1]-1;y=owner[0]-1}
  const root=owner?cell(x,y):hit;
  const shape=root?.blocked||root?.array?.DynamicAnchor||root?.array?.ArrayAnchor;
  if(!shape)return root?.type===16&&root.text==='#SPILL!'?{i,x,y,state:'unknown'}:null;
  const [columns,rows]=shape,cells=columns*rows;
  const area=[x,y,x+columns-1,y+rows-1];
  const state=!root.blocked?(root.array.ArrayAnchor?'fixed':'spilling'):
    area[2]>=maxCols||area[3]>=maxRows?'edge':cells>250000?'capacity':'blocked';
  return {i,x,y,state,columns,rows,cells,area};
}
const spillHelp={
  unknown:'No spill range was recorded here. Check the requested size or trace the formula back to its inputs.',
  edge:'The result would run past the worksheet edge. Choose another starting cell or return a smaller array.',
  capacity:'This result exceeds the 250,000-cell spill limit. Reduce its size or use a function that returns a summary.',
  blocked:'The formula needs the entire range. Inspect each obstruction before deciding what to move.',
  fixed:'This is a fixed array. Select the whole range to change it.',
  spilling:'This formula fills the range. Edit the first cell to change the result.'
};
const spillKinds={value:'Entered value',formula:'Formula',table:'Table',merge:'Merged cells',dynamic:'Another spill',fixed:'Fixed array'};
function spillInspection(scope,address){
  const point=scope.point(address);
  const {i}=point,s=book.sheets[i];
  const shape=spillExtent(i,point.x,point.y);
  agentRequire(shape,'Select a spill, an array cell or a #SPILL! result.');
  const {state,area,columns,rows,cells,x,y}=shape;
  const key=(x,y)=>y*maxCols+x;
  const problem='A required range is unavailable. Check visibility and protection before inspecting this spill.';
  function visible([l,t,r,d]){
    agentRequire(scope.visibleRange(i*tabStride+key(l,t),i*tabStride+key(Math.min(r,maxCols-1),Math.min(d,maxRows-1))),problem);
  }
  if(area)visible(area);
  const origin=agentAddress(i,x,y);
  const range=([l,t,r,d])=>agentAddress(i,l,t)+(r!==l||t!==d?':'+ref(r,d):'');
  const summary={origin,state,note:spillHelp[state]};
  if(area)Object.assign(summary,{columns,rows,cells,...(state!=='edge'?{range:range(area)}:{})});
  if(state==='edge'){
    summary.overflowRows=Math.max(0,y+rows-maxRows);
    summary.overflowColumns=Math.max(0,x+columns-maxCols);
    const units=(n,unit)=>n?n.toLocaleString('en-US')+' '+unit+(n===1?'':'s'):null;
    const past=[units(summary.overflowRows,'row'),units(summary.overflowColumns,'column')].filter(Boolean).join(' and ');
    summary.note='The result extends '+past+' past the worksheet edge. '+
      (cells>250000?'Use a smaller range or a summary. Moving it alone would still exceed the 250,000-cell spill limit.':
        'Start closer to A1 or use a smaller range.');
  }
  const items=[],occupied=new Set(),structures=new Set();
  if(state!=='blocked')return {shape,summary,items,occupied};
  const [l,t,r,d]=area;
  // Mark structural intersections first. A formula or header in a table
  // never becomes an independent, apparently removable obstruction.
  const covered=new Uint8Array(cells);
  const slot=(x,y)=>(y-t)*columns+x-l;
  let visited=0;
  function add(kind,box){
    if(!overlap(area,box))return;
    const [a,b,c,e]=box;
    const signature=kind+'@'+key(a,b);
    if(structures.has(signature))return;
    structures.add(signature);
    const left=Math.max(l,a),top=Math.max(t,b),right=Math.min(r,c),bottom=Math.min(d,e);
    visited+=(right-left+1)*(bottom-top+1);
    agentRequire(visited<=1000000,'Reduce overlapping ranges before inspecting this spill.');
    visible(box);
    for(let row=top;row<=bottom;row++)covered.fill(1,slot(left,row),slot(right,row)+1);
    items.push({kind,address:agentAddress(i,a,b),range:range(box),key:key(left,top)});
  }
  for(const rect of s.merges||[])if(rect[0]!==rect[2]||rect[1]!==rect[3])add('merge',rect);
  for(const table of s.tables||[])add('table',table.range);
  const source=model.inputs[i],results=model.results[i].cells;
  for(let row=t;row<=d;row++){
    for(let col=l;col<=r;col++){
      if((row===t&&col===l)||covered[slot(col,row)])continue;
      const id=key(col,row),cell=results.get(id);
      if(cell?.array){
        const other=spillExtent(i,col,row);
        agentRequire(other?.area,problem);
        add(other.state==='fixed'?'fixed':'dynamic',other.area);
        continue;
      }
      if(!source.has(id))continue;
      const at=agentAddress(i,col,row);
      items.push({kind:source.get(id).startsWith('=')?'formula':'value',address:at,range:at,key:id});
      occupied.add(id);
    }
  }
  items.sort((a,b)=>a.key-b.key);
  summary.occupied=occupied.size;
  summary.structures=structures.size;
  if(!items.length){summary.state='unknown';summary.note=spillHelp.unknown}
  return {shape,summary,items,occupied};
}
function agentSpill(scope,args){
  agentRequire(!model.pendingCalculation?.size,'Recalculate pending formulas before inspecting a spill.');
  const {summary,items,shape}=spillInspection(scope,args.address);
  if(args.suggestSpace&&['blocked','edge'].includes(summary.state)){
    const room=spillSpace(scope,shape);
    summary.space=room?quoteSheet(book.sheets[shape.i].name)+'!'+selectionAddress(room):null;
  }
  const page=agentPage(items,args);
  return {...summary,...page,items:page.items.map(({kind,address,range})=>({kind,address,range}))};
}

function spillHeadline(r){
  const status={spilling:'Dynamic array',fixed:'Fixed array',blocked:r.total+' obstruction'+(r.total===1?'':'s'),
    edge:'Past worksheet edge',capacity:'Over spill limit',unknown:'No confirmed obstruction'}[r.state];
  return status+(r.rows?' · '+r.rows.toLocaleString('en-US')+' rows × '+r.columns.toLocaleString('en-US')+' columns':'');
}
