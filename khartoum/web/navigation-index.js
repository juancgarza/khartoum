'use strict';
// The index holds addresses and object metadata, never evaluated formula
// strings or cell contents. Search does not change the active worksheet.
const navigationKinds={
  sheet:['Sheet','Sheet','Sheets'],table:['Table','Table2','Tables'],pivot:['PivotTable','TableProperties','PivotTables'],
  name:['Named range','Tags','Named ranges'],range:['Range','SquareDashed','Cell ranges'],
  plot:['Chart','ChartColumnIncreasing','Charts'],drawing:['Picture','GalleryHorizontalEnd','Pictures'],
  shape:['Shape','Square','Shapes'],control:['Control','SquareCheckBig','Controls'],slicer:['Slicer','ListFilter','Slicers']
};
function navigationNames(){
  const result=book.sheets.map(()=>[]);
  for(const name of book.names||[]){
    if(name.hidden||name.scope!=null&&book.sheets[name.scope]?.hidden)continue;
    try{
      // Resolve literal references, table names and unions on one sheet.
      // Constants, lambdas and dynamic expressions have no fixed target.
      const areas=nameAreas(name.formula,name.scope??book.index),i=areas[0]?.i;
      if(i==null||book.sheets[i].hidden||areas.some(a=>a.i!==i))continue;
      result[i].push({name,ranges:areas.map(area=>area.range)});
    }catch{} // A broken name remains available in Name Manager.
  }
  return result;
}
function navigationRegions(index,occupied){
  const {cells,rows}=model.results[index];
  if(!cells.size)return [];
  // Use the same Current Region logic as Ctrl+A, including spills. The
  // sparse row lists let us skip entire stretches of cells already covered.
  // Summarize very fragmented sheets without building a node per cell.
  const covers=occupied.slice(),regions=[];
  function summary(){
    let l=maxCols,t=maxRows,r=-1,d=-1;
    for(const [y,row] of rows){
      if(!row.length)continue;
      l=Math.min(l,row[0]-1);t=Math.min(t,y-1);r=Math.max(r,row.at(-1)-1);d=Math.max(d,y-1);
    }
    return l>r||occupied.some(area=>inRect(l,t,area)&&inRect(r,d,area))?[]:[{range:[l,t,r,d],summary:true}];
  }
  if(cells.size>150000||covers.length>256)return summary();
  for(const row of Array.from(rows.keys()).sort((a,b)=>a-b)){
    const lanes=rows.get(row),y=row-1;
    for(let j=0;j<lanes.length;){
      const x=lanes[j]-1;
      let area=covers.find(rect=>inRect(x,y,rect));
      if(!area){
        if(regions.length>=256)return summary();
        area=regionAround(x,y,index);covers.push(area);
        regions.push({range:area});
      }
      j=lowerBound(lanes,area[2]+2);
    }
  }
  return regions;
}
function navigationIndex(){
  const names=navigationNames();
  const result=[];
  for(const [i,tab] of book.sheets.entries()){
    if(tab.hidden==='veryHidden')continue;
    const key='sheet-'+i;
    const node={i,key,kind:'sheet',label:tab.name,hidden:!!tab.hidden,tab,items:null};
    result.push(node);
    // A hidden sheet is an explicit unhide target. Do not search its data.
    if(tab.hidden){node.items=[];continue}
    node.children=()=>{
      if(node.items)return node.items;
      const items=[],occupied=[];
      function add(kind,label,data){
        const index=data.index??items.length;
        const address=data.ranges?.map(storedAddress).join(', ')||data.range&&storedAddress(data.range)||
          (data.object&&Number.isInteger(data.object.x)?ref(data.object.x,data.object.y):'');
        const item={i,kind,key:key+'-'+kind+'-'+items.length,label,address,tab,index,...data};
        items.push(item);
      }
      for(const [index,t] of (tab.tables||[]).entries()){
        occupied.push(t.range);add('table',t.name,{index,range:t.range,object:t});
      }
      for(const [index,p] of (model.pivots?.[i]||[]).entries()){
        const range=p.filterOnly?pivotPageArea(p):p.range;
        if(!range)continue;
        occupied.push(range);add('pivot',p.name,{index,range,object:p});
      }
      for(const {name,ranges} of names[i]){
        const scope=name.scope==null?'Workbook':book.sheets[name.scope].name;
        add('name',name.name,{ranges,detail:scope});
      }
      if(tab.charts)for(const [index,p] of budgetPlotDefinitions().entries()){
        add('plot',p.title,{index,origin:'budget',object:p});
      }
      for(const [index,p] of (tab.plots||[]).entries()){
        add('plot',p.objectName||p.title||'Chart '+(index+1),{
          index,object:p,origin:'plots',detail:p.title,hidden:!!(p.hidden||tab.hidePlots)&&!tab.chartSheet});
      }
      for(const [index,p] of (tab.drawings||[]).entries()){
        add('drawing',p.objectName||p.alt||'Picture '+(index+1),{
          index,object:p,origin:'drawings',detail:p.alt,hidden:!!p.hidden});
      }
      for(const id of Object.keys(tab.pictures||{})){
        const [x,y]=position(id);
        add('drawing','Picture in '+id,{range:[x,y,x,y]});
      }
      for(const [kind,origin] of [['shape','shapes'],['control','controls'],['slicer','slicers']]){
        for(const [index,p] of (tab[origin]||[]).entries()){
          add(kind,p.caption||p.name||navigationKinds[kind][0]+' '+(index+1),{
            index,origin,object:p,detail:p.name,hidden:!!p.hidden});
        }
      }
      if(!tab.chartSheet)for(const {range,summary} of navigationRegions(i,occupied)){
        add('range',storedAddress(range),{range,detail:summary?'Used cells':''});
      }
      node.items=items;return items;
    };
  }
  return result;
}
function navigationMatches(node,terms){
  if(!terms.length)return true;
  const haystack=[node.tab.name,node.label,node.address,node.detail,navigationKinds[node.kind][0],
    node.hidden?'hidden':'',node.tab.chartSheet?'chart sheet':''].join(' ').toLocaleLowerCase().replaceAll('$','');
  return terms.every(t=>haystack.includes(t));
}
