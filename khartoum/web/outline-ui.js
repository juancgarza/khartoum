"use strict";
function outlineItems(){
  return [
    ['Group…',()=>outlinePanel(),'Rows3'],
    ...(outlineVisible()?[
      ['Ungroup…',()=>outlinePanel(true),'Rows3'],
      ['Outline settings…',outlineSettings,'Settings2']
    ]:[])
  ];
}
function outlinePanel(remove=false){
  const [l,t,r,d]=rect(),word=remove?'Ungroup':'Group',s=current();
  const rows='Rows '+(t+1)+(t===d?'':'–'+(d+1)),cols='Columns '+col(l)+(l===r?'':'–'+col(r));
  const axis=selectInput('Group by',[['y',rows],['x',cols]],remove&&!s.outline?.rows?.length||l<r&&t===d?'x':'y');
  const p=panel(word+' selection',word,()=>groupSelection(axis.value,remove));
  p.content.append(labelled('Group by',[axis]),element('small','',remove?
    'Remove one level from the selected rows or columns.':'Select the detail only. The summary stays visible when the group collapses.'));
  p.open(axis);
}
function outlineSettings(){
  const s=current(),o=s.outline||{};
  const below=checkBox('Summary rows below detail',!o.above),right=checkBox('Summary columns to the right',!o.left);
  const symbols=checkBox('Show outline symbols',!o.hidden);
  const p=panel('Outline settings','Apply',()=>{
    change(()=>Object.assign(o,{above:!below.el.checked,left:!right.el.checked,hidden:!symbols.el.checked}),true);
  });
  for(const axis of ['y','x']){
    const groups=outlineGroups(s,axis);
    if(!groups.length)continue;
    const name=axis==='x'?'columns':'rows',row=group();
    const depth=groups.reduce((n,g)=>Math.max(n,g[2]),0);
    for(let n=1;n<=depth+1;n++){
      const btn=action(String(n),()=>{outlineLevel(axis,n);p.dialog.close()},'outline');
      btn.setAttribute('aria-label','Show '+name+' level '+n);row.append(btn);
    }
    p.content.append(labelled('Show '+name+' through level',[row]));
  }
  p.content.append(below.row,right.row,symbols.row);
  p.footer.prepend(action('Clear outline',()=>{change(()=>delete s.outline);p.dialog.close()}));
  p.open();
}
// The strip is part of the table headings. It scrolls and virtualizes with
// the same rows and columns as the cells, including frozen panes.
const outlineUnit=19;
function outlineMetrics(g,s){
  g.outline={};
  if(s.outline?.hidden)return;
  for(const axis of ['x','y']){
    const groups=outlineGroups(s,axis);
    if(!groups.length)continue;
    const depth=groups.reduce((n,g)=>Math.max(n,g[2]),0),extra=(depth+1)*outlineUnit;
    const levels=outlineLevels(groups),buttons=new Map(),before=outlineBefore(s.outline,axis);
    for(const line of groups){
      let pos=outlineSummary(s.outline,axis,line);
      if(pos<0)pos=line[3]?line[1]+1:line[0];
      if(pos>=outlineLimit(axis))pos=line[3]?line[0]-1:line[1];
      if(!buttons.has(pos))buttons.set(pos,[]);
      buttons.get(pos).push(line);
    }
    g.outline[axis]={depth,extra,buttons,levels,before};
    if(axis==='x')g.top+=extra;else g.left+=extra;
  }
}
function outlineControl(label,fn){
  const el=element('button','outline-control');
  el.setAttribute('aria-label',label);el.title=label;el.type='button';
  el.onpointerdown=el.ondblclick=el.onkeydown=e=>e.stopPropagation();
  el.onclick=e=>{e.stopPropagation();attempt(fn);focusGrid()};
  return el;
}
function mountOutline(g,s,grid){
  for(const axis of ['x','y']){
    const meta=g.outline[axis];
    if(!meta)continue;
    const {extra,buttons,levels,depth}=meta,h=axis==='x',describe=h?col:n=>n+1;
    const edge=h?'top':'left',size=h?'height':'width',label=h?'columns':'rows';
    const corner=grid.rows[0].cells[0];
    for(let n=1;n<=depth+1;n++){
      const toggle=outlineControl('Show '+label+' level '+n,()=>outlineLevel(axis,n));
      toggle.textContent=n;toggle.classList.add('outline-depth',axis);toggle.style[edge]=(n-1)*outlineUnit+1+'px';
      corner.append(toggle);
    }
    function draw(th,id){
      const marks=buttons.get(id),level=levels.get(id)||0;
      th.style[h?'paddingTop':'paddingLeft']=extra+'px';
      const rail=element('div','outline-rail '+axis);rail.style[size]=extra+'px';
      for(let n=1;n<=level;n++){
        const line=element('div','outline-stem');line.style[edge]=(n-1)*outlineUnit+9+'px';
        if((levels.get(id+(meta.before?1:-1))||0)<n)line.classList.add(meta.before?'end':'start');
        rail.append(line);
      }
      for(const group of marks||[]){
        const [from,to,n,closed]=group;
        const title=(closed?'Expand ':'Collapse ')+label+' '+describe(from)+'–'+describe(to);
        const toggle=outlineControl(title,()=>outlineToggle(axis,group));
        toggle.setAttribute('aria-expanded',String(!closed));
        toggle.classList.add(closed?'expand':'collapse');
        toggle.style[edge]=(n-1)*outlineUnit+1+'px';
        rail.append(toggle);
      }
      th.append(rail);
    }
    if(h)for(const [x,i] of g.byColumn)draw(grid.rows[0].cells[i],x);
    else for(const [y,tr] of g.byRow)if(!tr.hidden)draw(tr.cells[0],y);
  }
}
