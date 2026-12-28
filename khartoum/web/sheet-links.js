'use strict';
// The same scoped trace supplies both the worksheet and read-only clients.
// Group by ordered sheet pair and count each consuming formula only once,
// even if it reads several (possibly overlapping) ranges on its source.
function worksheetNetwork(scope){
  const {graph,clipped}=traceReads();
  const nodes=scope.tabs().map((i,id)=>({i,id,name:book.sheets[i].name,inputs:0,outputs:0,formulas:0}));
  const size=nodes.length,index=new Map(nodes.map(n=>[n.i,n.id]));
  const pairs=new Map();
  let formulas=0,partial=clipped,protectedBudget=250000;
  const checked=new Map();
  function visible(first,last,tab){
    if(first===last||!sheetProtected(book.sheets[tab]))return scope.visibleRange(first,last);
    const id=first+'/'+last;
    if(checked.has(id))return checked.get(id);
    const cells=(last%maxCols-first%maxCols+1)*(Math.floor(last/maxCols)-Math.floor(first/maxCols)+1);
    if(cells>4096||cells>protectedBudget){partial=true;return false}
    protectedBudget-=cells;
    const allowed=scope.visibleRange(first,last);
    checked.set(id,allowed);
    return allowed;
  }
  for(const [owner,ranges] of graph.reads){
    const i=Math.floor(owner/tabStride),to=index.get(i);
    if(to===undefined||!model.inputs[i].get(owner%tabStride)?.startsWith('='))continue;
    let included=false;
    for(let j=0;j<ranges.length;j+=2){
      const first=ranges[j],last=ranges[j+1],tab=Math.floor(first/tabStride),from=index.get(tab);
      if(from===undefined||from===to||Math.floor(last/tabStride)!==tab)continue;
      if(!included&&!scope.visibleId(owner))break;
      if(!visible(first,last,tab))continue;
      if(!included){formulas++;nodes[to].formulas++;included=true}
      const key=from*size+to;
      let link=pairs.get(key);
      if(!link){
        link={key,from,to,formulas:0,refs:[],previous:-1};
        pairs.set(key,link);
        nodes[from].outputs++;nodes[to].inputs++;
      }
      if(link.previous!==owner){link.previous=owner;link.formulas++}
      link.refs.push({owner,first,last});
    }
  }
  const links=[...pairs.values()].sort((a,b)=>a.key-b.key);
  for(const link of links){
    delete link.previous;
    if(link.refs.length>1)link.refs.sort((a,b)=>a.owner-b.owner||a.first-b.first||a.last-b.last);
  }
  return {nodes,links,formulas,partial};
}

function worksheetLayout(network,focus){
  const {nodes,links}=network,sheets=nodes.length;
  const args={sheets,focus:focus??0,links:links.map(e=>e.key)};
  const {memory,blood_alloc,blood_free,worksheet_links:calculate_workbook}=engine;
  const layout=JSON.parse(runBloodWorkbook({memory,blood_alloc,blood_free,calculate_workbook},JSON.stringify(args),0));
  const groups=new Map();
  for(const g of layout.group)groups.set(g,(groups.get(g)||0)+1);
  const points=nodes.map((node,id)=>{
    const group=layout.group[id];
    return {...node,group,rank:layout.rank[id],members:groups.get(group),
      upstream:layout.upstream[id],downstream:layout.downstream[id]};
  });
  return {...network,nodes:points,focus,mutual:[...groups.values()].filter(size=>size>1).length};
}

// Incoming routes follow the shortest distance to the focus. Outgoing
// routes use distance from it. Preserve every edge found within the level
// limit, including back edges within a mutually linked group.
function worksheetLinkLevel({nodes},e,direction){
  return Math.min(direction==='dependents'?nodes.length+1:nodes[e.to].upstream+1,
    direction==='precedents'?nodes.length+1:nodes[e.from].downstream+1);
}
function worksheetLinks(layout,direction='both',depth=maxSheets){
  const {nodes,focus,links}=layout;
  if(focus==null)return links;
  const max=Math.min(depth,nodes.length);
  const level=e=>worksheetLinkLevel(layout,e,direction);
  return links.filter(e=>level(e)<=max).sort((a,b)=>level(a)-level(b)||a.key-b.key);
}

function worksheetExample({owner,first,last}){
  const target=auditPoint(owner),head=auditPoint(first);
  return {formula:agentAddress(target.i,target.x,target.y),
    reads:agentAddress(head.i,head.x,head.y)+(first===last?'':':'+auditPoint(last).addr)};
}

function worksheetSubset(layout,direction='both',depth=maxSheets){
  const links=worksheetLinks(layout,direction,depth),ids=new Set(),owners=new Set();
  const {focus}=layout;
  if(focus!==null)ids.add(focus);
  for(const e of links){
    ids.add(e.from);ids.add(e.to);
    for(const {owner} of e.refs)owners.add(owner);
  }
  const nodes=layout.nodes.filter(n=>focus==null||ids.has(n.id));
  return {links,nodes,formulas:owners.size,direction,depth};
}
