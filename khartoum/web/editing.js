"use strict";
// Keyboard, clipboard and formula entry work in worksheet coordinates, even when
// a source or destination is outside the mounted window.
const cmdKey=e=>e.ctrlKey||e.metaKey;
function attempt(fn){
  try{return fn()}catch(e){notice(e?.message||String(e))}
}
function selectionAddress([l,t,r,d]=rect()){
  return ref(l,t)+(l===r&&t===d?'':':'+ref(r,d));
}
function inRect(x,y,[l,t,r,d]){return x>=l&&y>=t&&x<=r&&y<=d}
function overlap(u,v){return u[0]<=v[2]&&v[0]<=u[2]&&u[1]<=v[3]&&v[1]<=u[3]}
function selectRect([l,t,r,d],scroll=false){
  a={x:l,y:t};b={x:r,y:d};if(scroll)revealCell(l,t);highlight();
}
function visibleArea(fn,range=rect()){
  const [l,t,r,d]=range;
  safeArea(l,t,r,d);
  for(let y=t;y<=d;y++){
    if(gridState.filters&&gridState.y.hidden(y))continue;
    for(let x=l;x<=r;x++)fn(x,y);
  }
}
function clearSelected(){
  const targets=rect();
  const spillSet=usedBounds().spills;
  writeCells(()=>visibleArea((x,y)=>{
    if(!raw(x,y)&&spillSet.some(p=>inRect(x,y,p)&&inRect(p[0],p[1],targets)))return;
    set(x,y,'');
  }));
}
function selectHeading(x,y,extend){
  const extent=usedBounds();
  if(x<0&&y<0)return selectRect([0,0,extent.x,extent.y]);
  const range=rect();
  if(y<0){
    a={x:extend?a.x:x,y:0};
    b={x,y:Math.max(extent.y,gridState.lines.at(-1)||0,extend?range[3]:0)};
  }else{
    a={x:0,y:extend?a.y:y};
    b={x:Math.max(extent.x,gridState.columns.at(-1)||0,extend?range[2]:0),y};
  }
  highlight();
}
function jumpEdge(dx,dy){
  const axis=dx?gridState.x:gridState.y,start=dx?b.x:b.y,sign=dx||dy;
  const coords=Array.from(dx?model.getColumnsWithData(book.index,b.y+1):model.getRowsWithData(book.index,b.x+1),
    i=>i-1).filter(i=>!axis.hidden(i)&&(dx?valueAt(i,b.y):valueAt(b.x,i))!=='').sort((a,b)=>a-b);
  let i=lowerBound(coords,start),target;
  if(coords[i]===start){
    target=start;
    while(coords[i+sign]!==undefined&&coords[i+sign]===axis.next(target,sign)){
      i+=sign;target=coords[i];
    }
    if(target===start)target=coords[i+sign];
  }else target=coords[sign>0?i:i-1];
  if(target===undefined){
    target=axis.filtered?axis.filtered.at(sign>0?-1:0):sign>0?(dx?maxCols:maxRows)-1:0;
    if(axis.hidden(target))target=axis.next(target,-sign);
  }
  return dx?[target,b.y]:[b.x,target];
}
// The lexer excludes quoted strings, names, and literal text. Its offsets are
// Unicode code points, so a preceding emoji must not break a reference.
function tokensOf(v){
  if(!v.startsWith('='))return [];
  try{return Iron.getTokens(v.slice(1))}catch{return []}
}
function translated(value,dx,dy){
  if(!dx&&!dy||!value||!/^[@=+]/.test(value))return value;
  const formula=inputText(value),chars=Array.from(formula.slice(1));
  if(!formula.startsWith('='))return value;
  const move=(part)=>{
    const x=part.column-1+(part.absolute_column?0:dx),y=part.row-1+(part.absolute_row?0:dy);
    if(x<0||y<0||x>=maxCols||y>=maxRows)return '#REF!';
    return (part.absolute_column?'$':'')+col(x)+(part.absolute_row?'$':'')+(y+1);
  };
  for(const {token,start,end} of tokensOf(formula).reverse()){
    const range=token.Range,cell=token.Reference;
    if(!range&&!cell)continue;
    const prior=chars.slice(start,end).join(''),last=prior.lastIndexOf('!');
    const prefix=last<0?prior.match(/^\s*/)[0]:prior.slice(0,last+1);
    let next;
    if(cell)next=move(cell);
    else{
      let left=move(range.left),right=move(range.right);
      const area=prior.slice(last+1).trim();
      if(left==='#REF!'||right==='#REF!')next='#REF!';
      else if(/^\$?[A-Z]+:\$?[A-Z]+$/i.test(area))next=left.replace(/\$?\d+$/,'')+':'+right.replace(/\$?\d+$/,'');
      else if(/^\$?\d+:\$?\d+$/.test(area))next=left.replace(/^\$?[A-Z]+/,'')+':'+right.replace(/^\$?[A-Z]+/,'');
      else next=left+':'+right;
    }
    chars.splice(start,end-start,...(prefix+next));
  }
  return '='+chars.join('');
}
function fillSelection(v){
  writeCells(()=>visibleArea((x,y)=>set(x,y,translated(v,x-a.x,y-a.y))));
}
function duplicateStyle(x,y,st){
  const addr=ref(x,y);
  if(st&&Object.keys(st).length)current().styles[addr]=structuredClone(st);
  else delete current().styles[addr];
}
function fillRange(src,dest,series=true){
  safeArea(...dest);
  const [l,t,r,d]=src,w=r-l+1,h=d-t+1;
  if(current().merges?.some(m=>overlap(m,dest)))throw Error('Unmerge the cells before filling.');
  const vertical=src[1]!==dest[1]||src[3]!==dest[3], horizontal=src[0]!==dest[0]||src[2]!==dest[2];
  const trends=new Map();
  if(series&&vertical!==horizontal&&(vertical?h:w)>1){
    for(let k=vertical?l:t;k<=(vertical?r:d);k++){
      const sequence=seq(vertical?h:w).map(i=>vertical?raw(k,t+i):raw(l+i,k));
      if(!sequence.every(numeric))continue;
      const step=+sequence[1]-+sequence[0];
      if(sequence.every((n,i)=>Math.abs(n-(+sequence[0]+step*i))<1e-9))trends.set(k,[+sequence[0],step]);
    }
  }
  change(()=>visibleArea((x,y)=>{
    if(inRect(x,y,src))return;
    const fromX=l+((x-l)%w+w)%w,fromY=t+((y-t)%h+h)%h;
    const trend=trends.get(vertical?x:y);
    const v=trend?String(+(trend[0]+trend[1]*(vertical?y-t:x-l)).toPrecision(14)):translated(raw(fromX,fromY),x-fromX,y-fromY);
    set(x,y,v);
    duplicateStyle(x,y,styleAt(fromX,fromY));
  },dest));
}
function fillDirection(dir){
  const [l,t,r,d]=rect();
  if(dir==='down'&&d===t||dir==='right'&&r===l)throw Error('Select the source and destination together.');
  fillRange(dir==='down'?[l,t,r,t]:[l,t,l,d],rect(),false);
}
function fillToNeighbor(){
  const [l,t,r,d]=rect();
  const adjacent=[l-1,r+1].find(x=>x>=0&&x<maxCols&&valueAt(x,d+1));
  if(adjacent===undefined)return;
  let end=d;
  while(end+1<maxRows&&valueAt(adjacent,end+1)&&end-d<blockLimit)end++;
  const range=[l,t,r,end];
  fillRange(rect(),range);selectRect(range);
}
function copyLiteral(x,y){
  const v=valueAt(x,y);
  if(v==='')return '';
  const type=model.getCellType(book.index,y+1,x+1);
  if(type===2)return /^[=+@'\-\d.$%]|^(?:true|false)$/i.test(v)?"'"+v:v;
  if(type===1){
    const n=numberAt(x,y,v);
    if(n!==null)return String(n);
  }
  return v;
}
function clipboardText(row){
  return row.map(v=>/[\r\n\t"]/.test(v)?'"'+v.replaceAll('"','""')+'"':v).join('\t');
}
function captureRange(cut=false){
  const bounds=rect(),[l,t,r,d]=bounds;
  safeArea(...bounds);
  if(cut&&gridState.filters)throw Error('Clear filters before moving a range.');
  const cells=[],lines=[];
  for(let y=t;y<=d;y++){
    if(gridState.filters&&gridState.y.hidden(y))continue;
    const row=[],line=[];
    for(let x=l;x<=r;x++){
      const text=valueAt(x,y);
      const type=model.getCellArrayStructure(book.index,y+1,x+1);
      if(cut&&(type.ArrayChild||type.DynamicChild))throw Error('Copy dynamic results as values.');
      row.push({x,y,v:raw(x,y),literal:copyLiteral(x,y),style:structuredClone(styleAt(x,y)),note:current().notes?.[ref(x,y)],link:current().links?.[ref(x,y)]});
      line.push(text);
    }
    cells.push(row);lines.push(clipboardText(line));
  }
  if(!cells.length)throw Error('Choose visible cells.');
  clipboard={cells,bounds,sheet:book.index,source:current(),cut,token:newDocumentId(),text:lines.join('\n')};
  if(cut)clipboard.clip=copyArea(...bounds);
  paintSelection();return clipboard;
}
function copyToSystem(cut){
  const clip=captureRange(cut);
  navigator.clipboard?.writeText(clip.text).catch(()=>notice('Copied within Khartoum. Use the keyboard shortcut to copy to another app.'));
  focusGrid();
}
function pasteCut(clip,x,y){
  const [l,t,r,d]=clip.bounds;
  if(clip.source!==book.sheets[clip.sheet]||clip.cells.some(row=>row.some(c=>(clip.source.rows[c.y]?.[c.x]??'')!==c.v)))throw Error('Source has changed. Cut the range again.');
  if(gridState.filters)throw Error('Clear filters before moving a range.');
  if(current().merges?.some(m=>overlap(m,[x,y,x+r-l,y+d-t]))||clip.source.merges?.some(m=>overlap(m,clip.bounds)))throw Error('Unmerge the cells before moving them.');
  model.setSelectedSheet(book.index);model.setSelectedCell(y+1,x+1);
  model.pasteFromClipboard(clip.sheet,clip.clip.range,clip.clip.data,true);
  for(const row of clip.cells)for(const c of row){
    put(clip.source,c.x,c.y,'');
    delete clip.source.styles[ref(c.x,c.y)];
    if(clip.source.notes)delete clip.source.notes[ref(c.x,c.y)];
    if(clip.source.links)delete clip.source.links[ref(c.x,c.y)];
  }
  for(const row of clip.cells)for(const c of row){
    const xx=x+c.x-l,yy=y+c.y-t;
    set(xx,yy,/^[=+@]/.test(c.v)?readSource(model,book.index,yy+1,xx+1):c.v);
    duplicateStyle(xx,yy,c.style);
    setNote(xx,yy,c.note);setLink(xx,yy,c.link);
  }
  refreshFormulas();
}
function pasteCells(mode='all',clip=clipboard){
  if(!clip)throw Error('Copy a range first or use Ctrl+V to paste from another app.');
  const [x,y,r,d]=rect(),transpose=mode==='transpose',h=transpose?clip.cells[0].length:clip.cells.length,
  w=transpose?clip.cells.length:clip.cells[0].length;
  const cut=clip.cut&&mode==='all';
  const repeat=!cut&&(r-x+1)%w===0&&(d-y+1)%h===0&&!gridState.filters;
  const width=repeat?r-x+1:w,height=repeat?d-y+1:h;
  safeArea(x,y,x+width-1,y+height-1);
  let lastY=y;
  const targets=seq(height).map(j=>{
    if(j){
      const n=gridState.filters?gridState.y.next(lastY,1):lastY+1;
      if(n===lastY||n>=maxRows)throw Error('Not enough visible rows. Clear the filter or paste higher.');
      lastY=n;
    }
    return lastY;
  });
  const dest=[x,y,x+width-1,lastY];
  if(current().merges?.some(m=>overlap(m,dest)))throw Error('Unmerge the destination before pasting.');
  const apply=()=>{
    if(cut)return pasteCut(clip,x,y);
    for(let j=0;j<height;j++)for(let i=0;i<width;i++){
      const c=transpose?clip.cells[i%w][j%h]:clip.cells[j%h][i%w];
      const xx=x+i,yy=targets[j];
      if(mode!=='formats'){
        const next=mode==='values'?c.literal:translated(c.v,xx-c.x,yy-c.y);
        set(xx,yy,next);
      }
      if(!['values','formulas'].includes(mode)){
        duplicateStyle(xx,yy,c.style);
        if(mode!=='formats'){setNote(xx,yy,c.note);setLink(xx,yy,c.link)}
      }
    }
  };
  if(mode==='values'||mode==='formulas')writeCells(apply);
  else change(apply,mode==='formats');
  if(cut)clipboard=null;
  selectRect(dest);focusGrid();
}
function pasteExternal(text){
  if(!text)return;
  const [l,t]=rect(),data=csvRows(text,'\t');
  const w=data.reduce((n,row)=>Math.max(n,row.length),0);
  if(!w)return;
  safeArea(l,t,l+w-1,t+data.length-1);
  let end=t;
  writeCells(()=>data.forEach((row,j)=>{
    if(j){
      const n=gridState.filters?gridState.y.next(end,1):end+1;
      if(n===end)throw Error('Clear the filter to paste more rows.');
      end=n;
    }
    row.forEach((v,i)=>set(l+i,end,v));
  }));
  selectRect([l,t,l+w-1,end]);
}
function handleClipboard(e){
  if(e.target!==grid)return;
  e.preventDefault();
  attempt(()=>{
    if(e.type==='paste'){
      const text=e.clipboardData.getData('text/plain');
      const internal=clipboard&&e.clipboardData.getData('application/x-khartoum')===clipboard.token;
      if(internal||pasteValuesOnly&&clipboard&&clipboard.text===text)pasteCells(pasteValuesOnly?'values':'all');
      else pasteExternal(text);
      pasteValuesOnly=false;return;
    }
    const clip=captureRange(e.type==='cut');
    e.clipboardData.setData('application/x-khartoum',clip.token);
    e.clipboardData.setData('text/plain',clip.text);
  });
}
let pasteValuesOnly=false;
function setNote(x,y,value){
  const s=current(),id=ref(x,y);
  if(value)(s.notes??={})[id]=String(value);
  else if(s.notes)delete s.notes[id];
}
function nextPosition(x,y,dx,dy){
  const m=mergeAt(x,y);
  if(m){if(dx>0)x=m[2];if(dy>0)y=m[3]}
  x=gridState.x.next(x,dx);y=gridState.y.next(y,dy);
  const target=mergeAt(x,y);
  return target?[target[0],target[1]]:[x,y];
}
function keyInGrid(e){
  if(e.target!==grid||!menu.hidden||e.isComposing)return;
  const key=e.key,lower=key.toLowerCase(),cmd=cmdKey(e),shift=e.shiftKey;
  const arrows={ArrowLeft:[-1,0],ArrowRight:[1,0],ArrowUp:[0,-1],ArrowDown:[0,1]};
  if(cmd&&lower==='v'){pasteValuesOnly=shift;return}
  const act=(fn)=>{e.preventDefault();attempt(fn)};
  const shortcuts={
    z:()=>$(shift?'redo':'undo').click(),y:()=>$('redo').click(),
    b:()=>$('bold').click(),i:()=>$('italic').click(),u:()=>$('underline').click(),
    '`':toggleFormulaDisplay,k:editLink,d:()=>fillDirection('down'),r:()=>fillDirection('right'),
    a:()=>selectHeading(-1,-1),g:()=>{$('address').focus();$('address').select()},
    h:()=>findCells(true),'/':showShortcuts,
    ';':()=>fillSelection(new Date().toLocaleDateString('en-US')),
    ' ':()=>selectHeading(a.x,-1,shift),
  };
  if(cmd&&Object.hasOwn(shortcuts,lower))return act(shortcuts[lower]);
  if(key===' '&&!shift&&validationAt(a.x,a.y)?.kind==='checkbox')return act(()=>writeCells(()=>set(a.x,a.y,valueAt(a.x,a.y)==='TRUE'?'FALSE':'TRUE')));
  if(key===' '&&shift)return act(()=>selectHeading(-1,a.y,false));
  if(key==='Escape')return act(()=>{clipboard=null;select(a.x,a.y)});
  if(key==='Home'||key==='End')return act(()=>{
    const end=usedBounds(),home=key==='Home';
    let x=home?0:end.x,y=cmd?(home?0:end.y):b.y;
    if(gridState.x.hidden(x))x=gridState.x.next(x,home?1:-1);
    if(gridState.y.hidden(y))y=gridState.y.next(y,home?1:-1);
    select(x,y,shift);
  });
  if(key==='PageDown'||key==='PageUp')return act(()=>{
    const dir=key==='PageDown'?1:-1;
    if(cmd){
      let i=book.index+dir;
      while(book.sheets[i]?.hidden)i+=dir;
      if(book.sheets[i])switchTo(i);
      return;
    }
    const axis=gridState.y;
    let y=b.y;
    for(let i=0;i<Math.max(1,Math.floor((axis.viewport-axis.leading)/axis.normal)-1);i++)y=axis.next(y,dir);
    select(b.x,y,shift);
  });
  if(Object.hasOwn(arrows,key))return act(()=>{
    const step=arrows[key];
    select(...(cmd?jumpEdge(...step):nextPosition(b.x,b.y,...step)),shift);
  });
  if(key==='Enter'||key==='Tab')return act(()=>{
    if(cmd)return fillSelection(raw(a.x,a.y));
    const dir=shift?-1:1;
    select(...nextPosition(a.x,a.y,key==='Tab'?dir:0,key==='Enter'?dir:0));
  });
  if(key==='Backspace'||key==='Delete')return act(clearSelected);
  if(key==='F2')return act(shift?editNote:()=>startEdit());
  if(key==='F9')return act(()=>{model.evaluate();resetValues();render();notice('Recalculated workbook')});
  if(cmd||e.altKey)return;
  if(key.length===1)return act(()=>startEdit(key));
}
function dimensions(axis,from,to,value){
  const horizontal=axis==='x',key=horizontal?'widths':'heights';
  if(to-from>50000)throw Error('Select fewer than 50,000 headers at once.');
  if(value!=null&&(!Number.isFinite(value)||value<(horizontal?24:14)||value>(horizontal?1200:600)))throw Error(horizontal?'Choose 24 to 1,200 pixels':'Choose 14 to 600 pixels');
  change(()=>{
    const map=current()[key]??={};
    for(let i=from;i<=to;i++){
      if(value==null)delete map[i];else map[i]=Math.round(value);
    }
  },true);
}
function chooseSize(axis){
  const [l,t,r,d]=rect(),h=axis==='x',s=h?l:t;
  ask(h?'Column width':'Row height',String(gridState[axis].size(s)),v=>dimensions(axis,s,h?r:d,+v),'Enter a size in pixels.','Apply');
}
const measureContext=document.createElement('canvas').getContext('2d');
function cellMeasure(v,st){
  measureContext.font=(st.italic?'italic ':'')+(st.bold?'bold ':'')+(st.size||13)+'px '+(st.font||'OpenMono');
  let w=0;
  for(const line of v.split('\n'))w=Math.max(w,measureContext.measureText(line).width);
  return Math.ceil(w)+24+(st.choices?.length?20:0);
}
function fitHeaders(axis,from,to){
  const h=axis==='x',result={};
  if(to-from>5000)throw Error('Select a smaller number of headers to fit.');
  for(let i=from;i<=to;i++)result[i]=h?48:26;
  for(const [x,y,v] of calculated()){
    const i=h?x:y;
    if(i<from||i>to||!v)continue;
    const st=styleAt(x,y),w=cellMeasure(v,st);
    const lines=st.wrap?v.split('\n').reduce((n,line)=>n+Math.max(1,Math.ceil((cellMeasure(line,st)-24)/Math.max(1,gridState.x.size(x)-20))),0):v.split('\n').length;
    result[i]=Math.min(h?900:600,Math.max(result[i],h?w:Math.ceil(lines*(st.size||13)*1.35+10)));
  }
  change(()=>Object.assign(current()[h?'widths':'heights']??={},result),true);
}
function autoSize(axis){
  const [l,t,r,d]=rect();fitHeaders(axis,axis==='x'?l:t,axis==='x'?r:d);
}
function toggleHeaders(axis,show){
  const h=axis==='x',key=h?'hiddenCols':'hiddenRows',s=current();
  const [l,t,r,d]=rect(),from=h?l:t,to=h?r:d;
  if(to-from>50000)throw Error('Choose fewer than 50,000 headers to hide.');
  if(!show&&gridState.filters&&axis==='y')throw Error('Clear filters before hiding rows.');
  change(()=>{
    if(show)delete s[key];
    else{
      const ids=new Set(s[key]||[]);
      for(let i=from;i<=to;i++)ids.add(i);
      s[key]=[...ids].sort((a,b)=>a-b);
      const step=to===(h?maxCols:maxRows)-1?-1:1;
      let n=step>0?to+1:from-1;
      while(ids.has(n))n+=step;
      if(n<0||n>=(h?maxCols:maxRows))throw Error('Keep at least one visible header.');
      a[axis]=n;b={...a};
    }
  },true);
  revealCell(a.x,a.y);
}
function freezePanes(columns,lines){
  if(columns>100||lines>100)throw Error('Freeze at most the first 100 rows or columns.');
  change(()=>{
    const s=current();
    delete s.freeze;s.freezeRows=lines;s.freezeCols=columns;
  },true);
  revealCell(a.x,a.y);
}
function setupHeaders(){
  for(const th of grid.querySelectorAll('th[scope]')){
    const h=th.scope==='col',axis=h?'x':'y',i=h?columnIndex(th):rowIndex(th),metric=gridState[axis];
    if(i>0&&metric.hidden(i-1))th.classList.add('gap-before');
    const grip=document.createElement('i');
    grip.className='resize-'+axis;
    grip.title='Drag to resize · Double-click to fit';
    grip.onpointerdown=e=>{
      if(e.button!==0)return;
      e.preventDefault();e.stopPropagation();
      const start=h?e.clientX:e.clientY,original=metric.size(i),ratio=(h?th.getBoundingClientRect().width:th.getBoundingClientRect().height)/original;
      const guide=document.createElement('div');
      guide.className='resize-guide '+axis;
      view.before(guide);
      const bounds=view.getBoundingClientRect();
      let next=original;
      function move(e){
        const here=h?e.clientX:e.clientY;
        next=Math.max(h?24:14,Math.min(h?1200:600,Math.round(original+(here-start)/ratio)));
        guide.style.cssText=h?'height:'+bounds.height+'px;left:'+here+'px;top:'+bounds.top+'px':'width:'+bounds.width+'px;top:'+here+'px;left:'+bounds.left+'px';
        guide.dataset.size=next+' px';
      }
      const done=e=>{
        window.removeEventListener('pointermove',move);
        window.removeEventListener('pointercancel',done);
        window.removeEventListener('pointerup',done);
        guide.remove();
        if(e.type==='pointerup'&&Math.abs(next-original)>=2)attempt(()=>dimensions(axis,i,i,next));
      };
      window.addEventListener('pointermove',move);
      window.addEventListener('pointerup',done);
      window.addEventListener('pointercancel',done);
    };
    grip.ondblclick=e=>{e.stopPropagation();attempt(()=>fitHeaders(axis,i,i))};
    th.append(grip);
  }
}
let dragSource,dragFrame=0,dragPoint;
function beginSelection(e){
  const c=e.target.closest('th,td');
  if(!c||e.button!==0)return;
  if(pickReference(e,c))return;
  if(cmdKey(e)&&c.classList.contains('linked')){
    e.preventDefault();attempt(()=>followLink(linkAt(columnIndex(c),rowIndex(c))));return;
  }
  const x=columnIndex(c),y=rowIndex(c);
  if(dirty||!edit.hidden||formulaHome)commit();
  focusGrid();
  if(x<0||y<0)return selectHeading(x,y,e.shiftKey);
  const box=c.getBoundingClientRect();
  filling=c.classList.contains('handle')&&Math.abs(e.clientX-box.right)<6&&Math.abs(e.clientY-box.bottom)<6;
  dragSource=rect();
  if(!filling)select(x,y,e.shiftKey,false);
  drag=e.pointerType==='mouse';
}
function trackSelection(c){
  const x=columnIndex(c),y=rowIndex(c);
  if(filling){
    const [l,t,r,d]=dragSource;
    const range=[Math.min(l,x),Math.min(t,y),Math.max(r,x),Math.max(d,y)];
    selectRect(range);
  }else if(x!==b.x||y!==b.y)select(x,y,true,false);
}
function dragScroll(){
  dragFrame=0;
  if(!drag&&!picking||!dragPoint)return;
  const box=view.getBoundingClientRect(),g=gridState;
  const left=box.left+g.x.leading*g.scale,top=box.top+g.y.leading*g.scale;
  const right=box.right-12,bottom=box.bottom-12;
  const {x,y}=dragPoint;
  const dx=x<left?-1:x>right?1:0,dy=y<top?-1:y>bottom?1:0;
  if(!dx&&!dy)return;
  view.scrollBy(dx*22,dy*18);showWindow();
  const td=document.elementFromPoint(Math.min(right-2,Math.max(left+2,x)),Math.min(bottom-2,Math.max(top+2,y)))?.closest('td');
  if(td&&grid.contains(td)){
    if(picking)extendPick(td);else trackSelection(td);
  }
  dragFrame=requestAnimationFrame(dragScroll);
}
function endSelection(cancel){
  const fill=filling;
  drag=filling=false;dragPoint=null;
  cancelAnimationFrame(dragFrame);dragFrame=0;
  if(!fill||cancel||rect().every((n,i)=>dragSource[i]===n))return;
  attempt(()=>fillRange(dragSource,rect()));
}
function editNote(){
  const x=a.x,y=a.y;
  ask('Note on '+ref(x,y),current().notes?.[ref(x,y)]||'',v=>change(()=>setNote(x,y,v),true),'Hover over the cell to read its note.');
}
function pasteMenu(el){
  popup(el,[['Paste all',()=>pasteCells()],['Values only',()=>pasteCells('values')],['Formulas and content',()=>pasteCells('formulas')],['Formatting only',()=>pasteCells('formats')],['Transpose',()=>pasteCells('transpose')]]);
}
function editMenu(el){
  popup(el,[
    ['Undo',()=>$('undo').click(),'Undo2'],['Redo',()=>$('redo').click(),'Redo2'],
    ['Cut',()=>copyToSystem(true),'Scissors'],['Copy',()=>copyToSystem(false),'Copy'],
    ['Paste',()=>pasteCells(),'ClipboardPaste'],['Paste special…',()=>pasteMenu(el),'ClipboardList'],
    ['Fill down',()=>fillDirection('down'),'ArrowDown'],['Fill right',()=>fillDirection('right'),'ArrowRight'],
    ['Find and replace…',()=>findCells(true),'Replace'],['Clear values',clearSelected,'Trash2'],
    ['Keyboard shortcuts',showShortcuts,'Keyboard']
  ]);
}
function cellContext(e){
  const td=e.target.closest('td,th');if(!td)return;
  e.preventDefault();
  const x=columnIndex(td),y=rowIndex(td);
  const el={getBoundingClientRect:()=>({left:e.clientX,top:e.clientY,bottom:e.clientY})};
  focusGrid();
  const [l,t,r,d]=rect();
  if(x<0||y<0){
    const h=y<0,axis=h?'x':'y',word=h?'column':'row';
    if(x<0&&y<0)return editMenu(el);
    if(h?(x<l||x>r||t!==0):(y<t||y>d||l!==0))selectHeading(x,y,false);
    const range=rect(),n=h?range[2]-range[0]+1:range[3]-range[1]+1,label=n===1?word:n+' '+word+'s';
    return popup(el,[
      ['Insert '+label+(h?' left':' above'),()=>shiftGrid(word,false,n),h?'Columns3':'Rows3'],
      ['Delete '+label,()=>shiftGrid(word,true,n),'Trash2'],
      ['Hide '+label,()=>toggleHeaders(axis,false),'EyeOff'],
      ['Show all '+word+'s',()=>toggleHeaders(axis,true),'Eye'],
      ['Resize '+label+'…',()=>chooseSize(axis),h?'UnfoldHorizontal':'UnfoldVertical'],
      ['Fit to contents',()=>autoSize(axis),h?'FoldHorizontal':'FoldVertical'],
      ['Freeze through '+word,()=>freezePanes(h?range[2]+1:current().freezeCols||0,h?gridState.y.fixed:range[3]+1),h?'PanelLeft':'PanelTop'],
      ...(h?[['Filter by this column…',()=>filterPanel(x),'ListFilter']]:[]),
      ['Clear values',clearSelected,'Trash2']
    ]);
  }
  if(!inRect(x,y,rect()))select(x,y);
  const has=current().notes?.[ref(a.x,a.y)];
  popup(el,[['Cut',()=>copyToSystem(true),'Scissors'],['Copy',()=>copyToSystem(false),'Copy'],
    ['Paste',()=>pasteCells(),'ClipboardPaste'],['Paste special…',()=>pasteMenu(el),'ClipboardList'],
    ['Insert row above',()=>shiftGrid('row',false),'Rows3'],['Insert column left',()=>shiftGrid('column',false),'Columns3'],
    ...(linkAllowed(linkAt(a.x,a.y))?[['Open link',()=>followLink(linkAt(a.x,a.y)),'Link']]:[]),
    ['Inspect cell…',inspectFormula,'SearchCode'],['Edit link…',editLink,'Link'],[has?'Edit note…':'Add note…',editNote,'StickyNote'],...(has?[['Remove note',()=>change(()=>setNote(a.x,a.y,''),true),'Trash2']]:[]),
    ['Clear values',clearSelected,'Trash2'],['Clear formatting',clearFormatting,'PaintBucket']]);
}
function clearFormatting(){change(()=>visibleArea((x,y)=>delete current().styles[ref(x,y)]),true)}
function installEditing(){
  grid.onpointerdown=beginSelection;
  grid.onpointerover=e=>{const td=e.target.closest('td');if(drag&&td)trackSelection(td)};
  grid.ondblclick=e=>{
    const td=e.target.closest('td');if(!td)return;
    const box=td.getBoundingClientRect();
    if(td.classList.contains('handle')&&Math.abs(e.clientX-box.right)<6&&Math.abs(e.clientY-box.bottom)<6)attempt(fillToNeighbor);
    else startEdit();
  };
  grid.oncontextmenu=cellContext;
  window.addEventListener('pointerup',()=>endSelection(false));
  window.addEventListener('pointercancel',()=>endSelection(true));
  window.addEventListener('pointermove',e=>{
    if(drag||picking){
      dragPoint={x:e.clientX,y:e.clientY};
      if(!dragFrame)dragFrame=requestAnimationFrame(dragScroll);
    }
  });
  view.onfocus=focusGrid;
  grid.onkeydown=keyInGrid;
  grid.oncut=grid.oncopy=grid.onpaste=handleClipboard;
  window.addEventListener('keyup',e=>{if(e.key.toLowerCase()==='v')pasteValuesOnly=false});
}
// A formula can be composed across tabs. Keep the original selection alive
// until the user commits or cancels, and never save the temporary sheet.
let formulaHome=null,transferring=false;
function visitForFormula(e,index){
  const input=document.activeElement;
  if(![bar,edit].includes(input)||!input.value.startsWith('='))return;
  e.preventDefault();e.stopPropagation();
  if(book.index===index)return;
  if(!formulaHome)formulaHome={index:book.index,a:{...a},b:{...b},sx:view.scrollLeft,sy:view.scrollTop};
  const start=input.selectionStart,end=input.selectionEnd,v=input.value,changed=dirty;
  transferring=true;
  bar.focus({preventScroll:true});edit.hidden=true;
  book.index=index;model.setSelectedSheet(index);
  a={x:0,y:0};b={...a};view.scrollTo(0,0);
  rows=400;cols=32;resetValues(false);render();
  bar.value=edit.value=v;bar.setSelectionRange(start,end);dirty=changed;
  transferring=false;
  showReferences(bar);
}
function returnFromFormula(){
  if(!formulaHome)return;
  const {index,a:anchor,b:other,sx,sy}=formulaHome;
  const v=bar.value,changed=dirty;
  formulaHome=null;book.index=index;model.setSelectedSheet(index);
  a=anchor;b=other;resetValues(false);render();
  view.scrollTo(sx,sy);showWindow();
  bar.value=v;dirty=changed;
}
const referenceColors=['#256bcc','#a048ab','#c36815','#097b63','#d04d62'];
function showReferences(input){
  for(const td of grid.querySelectorAll('.reference')){
    td.classList.remove('reference');td.style.removeProperty('--ref');
  }
  if(!input||!input.value.startsWith('='))return;
  let idx=0;
  for(const {token} of tokensOf(input.value)){
    const obj=token.Reference||token.Range;if(!obj)continue;
    const color=referenceColors[idx++%referenceColors.length];
    if(obj.sheet?obj.sheet.toLowerCase()!==current().name.toLowerCase():(formulaHome&&formulaHome.index!==book.index))continue;
    const first=obj.left||obj,last=obj.right||obj;
    if(idx>64)break;
    for(const y of gridState.lines){
      if(y+1<first.row||y+1>last.row)continue;
      for(const x of gridState.columns){
        if(x+1<first.column||x+1>last.column)continue;
        const td=cell(x,y);
        td?.classList.add('reference');td?.style.setProperty('--ref',color);
      }
    }
  }
}
function showArgument(input){
  const help=$('argument');
  help.hidden=true;
  showReferences(input);
  if(!input.value.startsWith('=')||!tips.hidden)return;
  const context=model.getFormulaCompletion(book.index,a.y+1,a.x+1,input.value,Array.from(input.value.slice(0,input.selectionStart)).length);
  const arg=context?.expecting?.find(k=>k.Argument)?.Argument;
  if(!arg)return;
  const [name,number]=arg;
  help.replaceChildren();
  const title=document.createElement('b');title.textContent=name+'(';
  help.append(title);
  const hint=hintFor(name);if(hint){
    const parts=hint.split(', ');
    parts.forEach((part,i)=>{
      if(i)help.append(', ');
      const el=document.createElement(i===Math.min(number,parts.length)-1?'b':'span');
      el.textContent=part;help.append(el);
    });
  }else help.append('argument '+number);
  help.append(')');
  const box=input.getBoundingClientRect();help.hidden=false;
  help.style.top=(box.bottom+help.offsetHeight+5<innerHeight?box.bottom+3:Math.max(4,box.top-help.offsetHeight-3))+'px';
  help.style.left=Math.max(4,Math.min(box.left,innerWidth-help.offsetWidth-5))+'px';
}
function updateEditor(input){
  if(input===edit&&!edit.hidden){
    const box=cellBox(a.x,a.y);
    edit.style.width=Math.max(box.offsetWidth,Math.min(gridState.w-gridState.x.screen(a.x)-10,cellMeasure(input.value,styleAt(a.x,a.y))+15))+'px';
    edit.style.height=box.offsetHeight+'px';
    edit.style.height=Math.max(box.offsetHeight,Math.min(240,edit.scrollHeight+3))+'px';
  }
  showArgument(input);
}
function commit(cancel=false,fill=false){
  transferring=true;edit.hidden=true;transferring=false;
  returnFromFormula();
  $('argument').hidden=true;tips.hidden=true;showReferences(null);
  if(dirty&&!cancel){
    const val=bar.value;
    dirty=false;
    try{
      if(fill)fillSelection(val);else writeCells(()=>set(a.x,a.y,val));
    }catch(e){bar.value=raw(a.x,a.y);notice(e.message||String(e));return false}
  }else{
    bar.value=raw(a.x,a.y);dirty=false;
  }
  return true;
}
function installInputs(){
  for(const input of [bar,edit]){
    input.oninput=()=>{
      dirty=true;
      if(input===edit)bar.value=edit.value;else edit.value=bar.value;
      updateEditor(input);
    };
    input.onkeyup=e=>{if(document.activeElement===input&&['ArrowLeft','ArrowRight','Home','End'].includes(e.key))updateEditor(input)};
    input.onclick=()=>updateEditor(input);
    input.onkeydown=e=>{
      if(e.isComposing||!['Enter','Escape','Tab'].includes(e.key))return;
      e.preventDefault();
      if(e.altKey&&e.key==='Enter'){
        input.setRangeText('\n',input.selectionStart,input.selectionEnd,'end');
        input.dispatchEvent(new Event('input'));return;
      }
      const fill=e.key==='Enter'&&cmdKey(e);
      const ok=commit(e.key==='Escape',fill);
      focusGrid();
      if(ok&&!fill&&e.key!=='Escape'){
        const dir=e.shiftKey?-1:1;
        select(...nextPosition(a.x,a.y,e.key==='Tab'?dir:0,e.key==='Enter'?dir:0));
      }
    };
    input.onblur=()=>{
      if(transferring)return;
      if(dirty||!edit.hidden||formulaHome)commit();
      else{$('argument').hidden=true;showReferences(null)}
    };
  }
}
function mergeAt(x,y){return current().merges?.find(m=>inRect(x,y,m))}
function showShortcuts(){
  const dlg=document.createElement('dialog');
  dlg.id='keys';dlg.setAttribute('aria-label','Keyboard shortcuts');
  const title=document.createElement('h2');title.append('Keyboard shortcuts');
  const close=button('Close','X',()=>dlg.close());title.append(close);dlg.append(title);
  for(const [key,label] of [
    ['F6 / Shift + F6','Move between worksheet controls'],
    ['Ctrl + arrows','Jump to the edge of data'],['Shift + arrows','Extend a selection'],
    ['Ctrl + Home / End','First or last used cell'],['Ctrl + Page ↑ / ↓','Change worksheet'],
    ['Ctrl + A / G','Select used cells or go to a range'],['Ctrl + F / H','Find or replace'],
    ['Ctrl + `','Show formulas'],['Ctrl + K','Edit a link'],['Ctrl + D / R','Fill down or right'],['Ctrl + Enter','Fill selection with an entry'],
    ['Ctrl + Shift + V','Paste values'],['F2 / Shift + F2','Edit cell or note'],
    ['F4','Cycle reference anchors'],['F9','Recalculate workbook'],['Alt + Enter','Line break in cell'],
    ['Ctrl + B / I / U','Bold, italic, underline'],['Ctrl + S','Download backup'],
    ['Ctrl + P','Print or save as PDF'],
    ['Ctrl + Z / Y','Undo or redo'],['Ctrl + /','Show shortcuts'],['F1','Command palette'],['Ctrl + Shift + P','Command palette'],['Alt + 1 / 2 / 3 / 4','Sheet, SQL, Buckets or Redis']
  ]){
    const row=document.createElement('div'),k=document.createElement('kbd');
    k.textContent=key;row.append(label,k);dlg.append(row);
  }
  dlg.onclose=()=>{dlg.remove();focusGrid()};document.body.append(dlg);dlg.showModal();
}
