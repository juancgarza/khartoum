"use strict";
const subtotalOperations=[[9,'Sum','Total'],[2,'Count numbers','Count'],[3,'Count','Count'],[1,'Average','Average'],
  [4,'Max','Max'],[5,'Min','Min'],[6,'Product','Product'],[7,'StdDev','StdDev'],[8,'StdDev population','StdDevp'],
  [10,'Variance','Var'],[11,'Variance population','Varp']];
// Plan all group boundaries in the original coordinate space. Duplicate
// insertion points are intentional (e.g. the last total and grand total).
function subtotalShifts(points,remove){
  const before=n=>lowerBound(points,n);
  const shiftBoundary=n=>n+(remove?-1:1)*before(n);
  const shift=remove?n=>points[before(n)]===n?null:shiftBoundary(n):n=>n+before(n+1);
  const shiftedRange=([l,t,r,d])=>{
    const first=remove?shiftBoundary(t):shift(t),last=remove?shiftBoundary(d+1)-1:shift(d);
    if(last>=maxRows)throw Error('This would push a range outside the sheet.');
    return first>last?null:[l,first,r,last];
  };
  return {horizontal:false,index:points[0],last:points.at(-1)+1,count:points.length,remove,shift,shiftBoundary,shiftedRange};
}
function subtotalRegion([l,t,r,d]){
  const s=current();
  requireUnprotected(s);
  safeArea(l,t,r,d);
  if(l===r||d<=t)throw Error('Select headings and data in at least two columns.');
  if(s.query||activeFilters(s).length)throw Error('Unlink the query or clear active filters first.');
  if(s.tables?.some(v=>v.range[1]<=d&&v.range[3]>t))throw Error('Convert the table to a range before adding subtotals.');
  if([...sheetPivots(s),...s.whatIf||[]].some(v=>v.range[1]<=d&&v.range[3]>t)||
    [...usedBounds().spills,...s.merges||[]].some(v=>v[1]<=d&&v[3]>t))
    throw Error('Choose rows without merged cells, data tables, PivotTables or array results.');
}
function subtotalGroups(area,fields,operation,above){
  const [,t,,d]=area,groups=[];
  const suffix=subtotalOperations.find(([op])=>op===operation)?.[2];
  if(!suffix)throw Error('Select a subtotal function.');
  function visit(first,last,depth,label){
    const x=fields[depth];
    groups.push({first,last,depth,at:above?first:last+1,x:fields[Math.max(0,depth-1)],label});
    if(x===undefined)return;
    let start=first,value=valueAt(x,first);
    for(let y=first+1;y<=last+1;y++){
      const next=y<=last?valueAt(x,y):null;
      if(next===null||next.toUpperCase()!==value.toUpperCase()){
        visit(start,y-1,depth+1,(value||'(blank)')+' '+suffix);
        value=next;start=y;
      }
    }
  }
  visit(t+1,d,0,'Grand '+suffix);
  groups.sort((a,b)=>a.at-b.at||(above?1:-1)*(a.depth-b.depth));
  return groups;
}
function insertSubtotals(area,{fields,columns,operation,above=false,breaks=false,hidden=false}){
  subtotalRegion(area);
  if(!fields.length||!columns.length||fields.length>6||new Set(fields).size!==fields.length||fields.some(x=>columns.includes(x)))
    throw Error('Choose different grouping and subtotal columns.');
  const s=current(),[l,t,r,d]=area,groups=subtotalGroups(area,fields,operation,above);
  const points=groups.map(g=>g.at),plan=subtotalShifts(points,false);
  const end=d+points.length;
  safeArea(l,t,r,end);
  if((s.outline?.rows||[]).some(([a,b])=>a<=d&&b>t))throw Error('Clear the existing row groups first.');
  const samples=columns.map(x=>styleAt(x,t+1));
  const codes=columns.map((_,i)=>[2,3].includes(operation)?null:decimalFormat(samples[i]));
  const subtotal={bold:true,bg:'#f7f1ee',color:'#4a1e27'},grand={bold:true,bg:'#592331',color:'#ffffff'};
  change(()=>{
    applyGridShift(plan);
    const levels=outlineLevels(outlineGroups(s,'y')),closures=new Set(outlineGroups(s,'y').filter(g=>g[3]).map(g=>g[0]+':'+g[1]));
    const newBreaks=new Set(s.page?.rowBreaks);
    for(const [j,g] of groups.entries()){
      const y=g.at+j,from=above?y+1:plan.shift(g.first),to=above?plan.shift(g.last):y-1;
      const style=g.depth?subtotal:grand;
      for(let row=from;row<=to;row++)levels.set(row,Math.max(levels.get(row)||0,g.depth+1));
      if(breaks&&g.depth===1&&g.last<d)newBreaks.add(above?to+1:y+1);
      for(let x=l;x<=r;x++)s.styles[ref(x,y)]={...style};
      put(s,g.x,y,excelLiteral(g.label));
      for(const [k,x] of columns.entries()){
        put(s,x,y,'=SUBTOTAL('+(operation+(hidden?100:0))+','+ref(x,from)+':'+ref(x,to)+')');
        if(codes[k])s.styles[ref(x,y)].numFmt=codes[k];
      }
    }
    storeGroups(s,'y',outlineIntervals(levels,(l,r)=>closures.has(l+':'+r)));
    s.outline.above=above;
    if(breaks){
      if(newBreaks.size>1026)throw Error('Use at most 1,026 manual row breaks.');
      (s.page??={}).rowBreaks=[...newBreaks].sort((a,b)=>a-b);
      if(s.print?.fit==='page')s.print.fit='width';
    }
    if(s.autoFilter&&overlap(area,s.autoFilter))delete s.autoFilter;
    for(const key of ['sortState','filterSort'])if(s[key]&&overlap(area,s[key].range))delete s[key];
    a={x:l,y:t};b={x:r,y:end};
  });
  revealCell(l,t);notice((groups.length-1)+' group totals and a grand total added');
}
function subtotalRows([l,t,r,d]){
  const list=[];
  for(let y=t+1;y<=d;y++)for(let x=l;x<=r;x++)if(/^=SUBTOTAL\(/i.test(raw(x,y))){
    list.push(y);break;
  }
  return list;
}
function removeSubtotals(area,points){
  const [l,t,r,d]=area,s=current(),remove=new Set(points);
  subtotalRegion(area);
  if(!remove.size)throw Error('Select a range that contains subtotal rows.');
  const labels=new Set();
  for(const [x,y,v] of entries(s))if(remove.has(y)){
    if(x<l||x>r)throw Error('Move the other data on row '+(y+1)+' before removing it.');
    if(/^=SUBTOTAL\(/i.test(v))continue;
    if(labels.has(y)||!/(?:^| )(?:total|count|average|max|min|product|stddevp?|varp?)$/i.test(v)||/^[=+@]/.test(v))
      throw Error('Check the unrelated value at '+ref(x,y)+' before deleting its row.');
    labels.add(y);
  }
  for(const key of ['notes','pictures','links'])for(const addr of Object.keys(s[key]||{}))if(remove.has(position(addr)[1]))
    throw Error('Move the content at '+addr+' before removing subtotals.');
  change(()=>{
    storeGroups(s,'y',outlineGroups(s,'y').filter(([from,to])=>from<=t||to>d));
    if(s.page?.rowBreaks)s.page.rowBreaks=s.page.rowBreaks.filter(n=>!remove.has(n)&&!remove.has(n-1));
    applyGridShift(subtotalShifts(points,true));
    a={x:l,y:t};b={x:r,y:d-points.length};
  });
  revealCell(l,t);
}
function subtotalPanel(){
  const area=analysisArea(),[l,t,r,d]=area;
  subtotalRegion(area);
  const existing=subtotalRows(area);
  if(existing.length){
    const p=panel('Remove subtotals','Remove rows',()=>removeSubtotals(area,existing));
    p.content.append(element('p','','Remove '+existing.length+' entire rows containing SUBTOTAL formulas and the groups inside '+selectionAddress(area)+'?'),
      element('small','','Rows '+existing.slice(0,32).map(n=>n+1).join(', ')+(existing.length>32?'…':'')));
    p.open();return;
  }
  const options=columnOptions(area),fields=[],holder=element('div','levels');
  const op=selectInput('Use function',subtotalOperations,9);
  const above=checkBox('Summary below data',!current().outline?.above);
  const page=checkBox('Page break between groups'),visible=checkBox('Ignore manually hidden rows');
  const list=element('div','filter-list'),count=element('small');
  const checks=options.map(([x,label])=>{
    const item=checkBox(label);
    list.append(item.row);return item.el;
  });
  const selected=()=>fields.map(field=>+field.value);
  const p=panel('Subtotal','Insert subtotals',()=>insertSubtotals(area,{
    fields:selected(),operation:+op.value,above:!above.el.checked,breaks:page.el.checked,hidden:visible.el.checked,
    columns:checks.flatMap((c,i)=>c.checked?[l+i]:[])
  }));
  const add=action('Then by',()=>field(),'outline','Plus');
  function update(){
    const ids=selected(),disabled=new Set(ids);
    for(const [i,c] of checks.entries()){
      c.disabled=disabled.has(l+i);
      if(c.disabled)c.checked=false;
    }
    add.disabled=ids.length>=Math.min(r-l,6);
    const n=subtotalGroups(area,ids,+op.value,!above.el.checked).length-1;
    count.textContent=n+' groups · '+(d-t)+' source rows · one grand total';
  }
  function field(){
    const chosen=options.find(([x])=>!selected().includes(x));
    const input=selectInput(fields.length?'Then by column':'At each change in',options,chosen[0]);
    const row=group(input);
    if(fields.length){
      const del=button('Remove grouping','X',()=>{fields.splice(fields.indexOf(input),1);row.remove();update()});
      del.type='button';row.append(del);
    }
    input.onchange=update;fields.push(input);holder.append(row);update();
  }
  field();
  for(let x=r;x>l;x--)if(numberAt(x,t+1)!==null){checks[x-l].checked=true;break}
  p.content.append(element('p','','Group consecutive rows in '+selectionAddress(area)+'. Sort by the grouping columns first to keep matching items together.'),
    labelled('At each change in',[holder]),add,labelled('Use function',[op]),labelled('Add subtotal to',[list]),above.row,page.row,visible.row,count);
  p.open(fields[0]);
}
