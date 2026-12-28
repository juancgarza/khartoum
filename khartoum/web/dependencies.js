"use strict";
// Index only the reads reported by Blood. Keep large rectangles as ranges,
// not a million reverse-map entries. No JavaScript expression evaluation.
class DependencyIndex{
  constructor(){
    this.reads=new Map();
    this.singles=new Map();
    this.bands=new Map();
    this.long=new Map();
  }
  add(owner,first,last){
    if(!this.reads.has(owner))this.reads.set(owner,[]);
    this.reads.get(owner).push(first,last);
    if(first===last){
      if(!this.singles.has(first))this.singles.set(first,[]);
      this.singles.get(first).push(owner);
      return;
    }
    const start=Math.floor(first/524288),end=Math.floor(last/524288);
    const edge={owner,first,last};
    if(end-start>7){
      const tab=Math.floor(first/tabStride);
      if(!this.long.has(tab))this.long.set(tab,[]);
      this.long.get(tab).push(edge);
    }else for(let band=start;band<=end;band++){
      if(!this.bands.has(band))this.bands.set(band,[]);
      this.bands.get(band).push(edge);
    }
  }
  affected(changed){
    const dirty=new Set(changed);
    // Set iteration visits appended items and stops at previously seen cells.
    for(const id of dirty){
      for(const owner of this.singles.get(id)||[])dirty.add(owner);
      const x=id%maxCols;
      for(const edges of [this.bands.get(Math.floor(id/524288)),this.long.get(Math.floor(id/tabStride))]){
        if(!edges)continue;
        for(const {owner,first,last} of edges){
          if(id>=first&&id<=last&&x>=first%maxCols&&x<=last%maxCols)dirty.add(owner);
        }
      }
    }
    return dirty;
  }
  precedents(dirty){
    const cached=new Set();
    let budget=blockLimit;
    for(const id of dirty){
      const deps=this.reads.get(id);
      if(!deps)continue;
      for(let i=0;i<deps.length;i+=2){
        const start=deps[i],end=deps[i+1];
        const width=end%maxCols-start%maxCols+1;
        budget-=width*(Math.floor((end-start)/maxCols)+1);
        if(budget<0)return null;
        for(let row=start;row<=end;row+=maxCols){
          for(let key=row;key<row+width;key++)if(!dirty.has(key))cached.add(key);
        }
      }
    }
    return cached;
  }
}

// A patch is atomic. A new IF branch, lookup result, spill or volatile read
// discards the speculative output and asks Blood for a fresh dependency graph.
function applyBloodPatch(m,changed){
  const graph=m.dependencies;
  const dirty=graph.affected(changed);
  if(dirty.size>blockLimit)return false;
  const cached=graph.precedents(dirty);
  if(!cached)return false;
  const lines=m.header();
  lines.push('P\t1');
  for(const id of dirty){
    const raw=m.inputs[Math.floor(id/tabStride)].get(id%tabStride);
    if(!raw)return false;
    lines.push(id+'\t'+packCellText(raw));
  }
  for(const id of cached){
    const cell=m.results[Math.floor(id/tabStride)].cells.get(id%tabStride);
    if(cell){
      const shape=cell.array?.DynamicAnchor;
      if(cell.array&&(!shape||shape[0]!==1||shape[1]!==1))return false;
      lines.push(cell.record??=((shape?'CS':'C')+id+'\t'+cell.type+'\t'+packCellText(cell.text)));
    }
  }
  const output=runBloodWorkbook(engine,lines.join('\n'),Date.now()/86400000+25569);
  const updates=new Map(),readIndex=new Map();
  for(const {id,type,width,height,text} of bloodResults(output)){
    if(type===21||type===22||type===27)return false;
    if(type===20){
      const deps=graph.reads.get(id),offset=readIndex.get(id)||0;
      if(!deps||deps[offset]!==width||deps[offset+1]!==height)return false;
      readIndex.set(id,offset+2);
      continue;
    }
    if(id>=linkBase||width!==1||height>1||!dirty.has(id))return false;
    const tab=Math.floor(id/tabStride),key=id%tabStride,raw=m.inputs[tab].get(key);
    const prev=m.results[tab].cells.get(key),array=prev?.array;
    if(height===0){
      if(array?.DynamicAnchor?.[0]!==1||array.DynamicAnchor[1]!==1)return false;
    }else if(array)return false;
    updates.set(id,{type,text,array,formatted:type===1?defaultDisplay(raw,text,m.date1904):text});
  }
  if(updates.size!==dirty.size)return false;
  for(const id of dirty)if((graph.reads.get(id)?.length||0)!==(readIndex.get(id)||0))return false;
  for(const [id,cell] of updates)m.results[Math.floor(id/tabStride)].cells.set(id%tabStride,cell);
  m.ruleStats.clear();
  return true;
}
