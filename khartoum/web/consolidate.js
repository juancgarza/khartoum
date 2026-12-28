"use strict";
const consolidationOps=[
  ['sum','Sum','SUM'],['average','Average','AVERAGE'],['count','Count','COUNTA'],['countNums','Count numbers','COUNT'],
  ['min','Min','MIN'],['max','Max','MAX'],['product','Product','PRODUCT'],['stdDev','Standard deviation · sample','STDEV'],
  ['stdDevp','Standard deviation · population','STDEVP'],['var','Variance · sample','VAR'],['varp','Variance · population','VARP']
];
// Resolve one line per rectangle. A single Jan:Mar!A1:C4 can supply three
// rectangles. Keep the source order when merging previously unseen labels.
function consolidationAreas(lines){
  const inputs=[],tabs=book.sheets.map(s=>s.name);
  let total=0;
  function append(i,range){
    const [l,t,r,d]=range;
    const text=quoteSheet(tabs[i])+'!'+selectionAddress(range);
    safeArea(l,t,r,d);
    total+=(r-l+1)*(d-t+1);
    if(inputs.length>=255||total>blockLimit)throw Error('Use up to 255 sources and 250,000 cells.');
    if(inputs.some(input=>input.text===text))throw Error('Remove the duplicate reference to '+text+'.');
    inputs.push({i,range,text});
  }
  for(const line of lines){
    const raw=line.trim().replace(/^=/,'');
    if(!raw)continue;
    const [token]=tokensOf('='+raw);
    const span=token?.raw===raw&&spanIndices(token.token.Range?.sheet||token.token.Reference?.sheet,tabs);
    if(!span){
      const {i,range}=sourceArea(raw);
      append(i,range);
    }else{
      const range=rangeOf(raw.slice(token.prefix.length));
      for(let i=span[0];i<=span[1];i++)append(i,range);
    }
  }
  if(!inputs.length)throw Error('Enter at least one source range.');
  return inputs;
}
function buildConsolidation(options){
  const {top,left,link,op,lines}=options;
  const fn=consolidationOps.find(a=>a[0]===op)?.[2];
  if(!fn)throw Error('Select a consolidation function.');
  const inputs=consolidationAreas(lines),groups=new Map(),colLabels=new Map(),rowLabels=new Map();
  const header=Number(top),stub=Number(left);
  let corner='',width=0,height=0,chars=0;
  for(const {i,range:[l,t,r,d],text} of inputs){
    if(r<l+stub||d<t+header)throw Error('No data remains after the labels in '+text+'.');
    const prefix=quoteSheet(book.sheets[i].name)+'!';
    const read=(x,y)=>model.getCell(i,y+1,x+1);
    const index=(x,y,labels)=>{
      const cell=read(x,y),label=cell?.text.trim();
      if(!label||cell.type===16)throw Error('Add a label at '+prefix+ref(x,y)+' or turn off that label option.');
      const key=label.toUpperCase();
      if(!labels.has(key))labels.set(key,{label,index:labels.size});
      return labels.get(key).index;
    };
    if(header&&stub&&!corner)corner=read(l,t)?.text||'';
    const cols=seq(r-l+1-stub).map(v=>stub+(top?index(l+stub+v,t,colLabels):v));
    for(let y=t+header;y<=d;y++){
      const row=header+(left?index(l,y,rowLabels):y-t-header);
      height=Math.max(height,row+1);
      for(let x=l+stub;x<=r;x++){
        const column=cols[x-l-stub];
        width=Math.max(width,column+1);
        if(width>maxCols||height*width>50000)throw Error('Limit the result to 50,000 cells and 16,384 columns.');
        const key=row*maxCols+column;
        let g=groups.get(key);
        if(!g)groups.set(key,g={x:column,y:row,args:[]});
        const expr=prefix+absolute(x,y);
        if((chars+=expr.length)>8000000)throw Error('Reduce the number of references in the report.');
        if(g.args.length>=255)throw Error('More than 255 values match one row and column. Split the report.');
        g.args.push(expr);
      }
    }
  }
  const out=sheet(uniqueName('Consolidated'),seq(height).map(()=>[]));
  out.widths=Object.fromEntries(seq(width).map(x=>[x,x===0&&left?186:132]));
  out.freezeRows=header;out.freezeCols=stub;
  out.notes={};
  out.consolidation={op,top,left,link,ranges:inputs.map(s=>({ref:s.text}))};
  const writeLabel=(x,y,label)=>{
    out.rows[y][x]=excelLiteral(label);
    out.styles[ref(x,y)]=top&&!y?{bold:true,bg:'#5c1f35',color:'#fffaf5',align:'left'}:
      {bold:true,bg:'#fbe7eb',color:'#69223a',align:'left'};
  };
  if(top&&left)writeLabel(0,0,corner);
  if(top)for(const {index,label} of colLabels.values())writeLabel(stub+index,0,label);
  if(left)for(const {index,label} of rowLabels.values())writeLabel(0,header+index,label);
  const probes=Array.from(groups.values(),({args,x,y})=>{
    const formula=fn+'('+args.join(',')+')';
    if(formula.length>8191)throw Error('Reduce source count or shorten sheet names to fit the formula in '+ref(x,y)+'.');
    return {x,y,i:book.index,formula};
  });
  const sample=seq(Math.min(height,9)).map(y=>seq(Math.min(width,7)).map(x=>(out.rows[y][x]||'').replace(/^'/,'')));
  const answers=model.probe(probes);
  let failures=0;
  for(const [j,{x,y,formula}] of probes.entries()){
    const [cell]=answers[j];
    if(!cell)throw Error('No result from '+fn+'. Check your source cells.');
    if(cell.type===16)failures++;
    out.rows[y][x]=link?'='+formula:cell.text;
    if(y<sample.length&&x<sample[y].length)sample[y][x]=cell.text;
  }
  return {out,sample,width,height,failures,sources:inputs.map(v=>v.text)};
}
function validConsolidation(c){
  if(!c||!consolidationOps.some(([op])=>c.op===op)||![c.top,c.left,c.link].every(v=>typeof v==='boolean')||
    !Array.isArray(c.ranges)||!c.ranges.length||c.ranges.length>255||
    c.ranges.some(r=>typeof r?.ref!=='string'||!r.ref.trim()||r.ref.length>1024))
    throw Error('Invalid consolidation settings.');
}
function readConsolidation(s,xml,warnings){
  const node=child(xml.documentElement,'dataConsolidate');
  if(!node)return;
  try{
    const op=attr(node,'function')||'sum';
    const ranges=descendants(node,'dataRef').map(n=>{
      if(attr(n,'r:id')||relAttr(n))throw Error('External source');
      if(attr(n,'name'))return {ref:attr(n,'name')};
      const source=attr(n,'sheet')||s.name;
      validateName(source);
      return {ref:quoteSheet(source)+'!'+selectionAddress(rangeOf(attr(n,'ref')))};
    });
    const settings={op,top:flag(node,'topLabels'),left:flag(node,'leftLabels')||flag(node,'startLabels'),link:flag(node,'link'),ranges};
    validConsolidation(settings);s.consolidation=settings;
  }catch{warnings.add('Some external or invalid consolidation settings were skipped. The worksheet cells were kept.')}
}
function writeConsolidation({xml,s,i}){
  const c=s.consolidation;
  if(!c)return;
  const sources=[];
  for(const {ref:source} of c.ranges){
    if(book.names?.some(n=>n.name.toLowerCase()===source.toLowerCase()&&(n.scope==null||n.scope===i))){
      sources.push({name:source});continue;
    }
    try{
      const area=sourceArea(source,i);
      sources.push({sheet:book.sheets[area.i].name,ref:selectionAddress(area.range)});
    }catch{} // A removed source must not become an external link.
  }
  if(!sources.length)return;
  const node=sheetTag(xml,'dataConsolidate',{function:c.op,topLabels:+c.top,leftLabels:+c.left,link:+c.link});
  const list=xmlChild(node,'dataRefs',{count:sources.length});
  for(const attrs of sources)xmlChild(list,'dataRef',attrs);
}
