"use strict";
function moveRecordCell(c,x,y,dx,dy){
  set(x,y,c?translated(c.v,dx,dy):'');
  duplicateStyle(x,y,c?.style);setAnnotations(x,y,c);setReading(x,y,c?.reading);setTextRuns(x,y,c?.runs);setCellPicture(x,y,c?.picture);
  if(current().links){
    if(c?.link)current().links[ref(x,y)]=c.link;else delete current().links[ref(x,y)];
  }
}
function rearrange(records,range,owner,state){
  const [l,t,r,d]=range;
  change(()=>{
    for(let y=t;y<=d;y++){
      const row=records[y-t];
      for(let x=l;x<=r;x++)moveRecordCell(row?.cells[x-l],x,y,0,row?y-row.y:0);
    }
    if(owner){
      if(state.inFilter&&owner.filterSort)owner.filterSort=state;
      else owner.sortState=state;
    }
    delete current().savedFilterRows;
  });
}
function makeSortState(range,keys,{across=false,sensitive=false}={}){
  const [l,t,r,d]=range;
  return {range:range.slice(),across,sensitive,keys:keys.map(({x,order,by='value',list,color,icon})=>({
    range:across?[l,x,r,x]:[x,t,x,d],by,order,...(list?{list}:{}),...(color?{color}:{}),...(icon?{icon}:{})
  }))};
}
function sortComparator(state){
  const {across,sensitive}=state,base=state.range[across?1:0];
  const collator=new Intl.Collator('en',{numeric:true,caseFirst:'lower',sensitivity:sensitive?'variant':'base'});
  const fold=str=>sensitive?str:str.toLowerCase();
  const levels=state.keys.map(k=>{
    const pos=k.range[across?1:0]-base;
    const custom=k.list?.split(',').map(v=>fold(v.trim()));
    const ranks=custom?new Map(custom.map((v,i)=>[v,i])):null;
    function compare(a,b){
      if(k.by!=='value'){
        const matches=c=>{
          const st=c.visual||c.style;
          if(k.by==='icon')return st.symbol?.family===k.icon.family&&st.symbol.index===k.icon.index;
          return String(st[k.by==='fontColor'?'color':'bg']||'').toLowerCase()===k.color.toLowerCase();
        };
        return k.order*(Number(matches(b))-Number(matches(a)));
      }
      if(a.text===''||b.text==='')return Number(a.text==='')-Number(b.text==='');
      if(ranks){
        const left=ranks.get(fold(a.text)),right=ranks.get(fold(b.text));
        if(left!=null||right!=null){
          if(left==null||right==null)return left==null?1:-1;
          return k.order*(left-right);
        }
      }
      if(a.n!==null&&b.n!==null)return k.order*(a.n-b.n);
      if(a.n!==null||b.n!==null)return a.n!==null?-k.order:k.order;
      return k.order*collator.compare(a.text,b.text);
    }
    return {pos,compare};
  });
  return (a,b)=>{
    for(const {pos,compare} of levels){
      const diff=compare(a.cells[pos],b.cells[pos]);if(diff)return diff;
    }
    return a.y-b.y;
  };
}
function applySortState(owner,state){
  const table=owner===current()?null:owner;
  validateSortState(state);
  requireAction(current(),'sort');
  const {range,keys,across}=state,[l,t,r,d]=range;
  if(sheetProtected(current()))visibleArea((x,y)=>requireWritable(current(),x,y),range);
  const axis=across?1:0;
  if(keys.some(k=>k.range[axis]<range[axis]||k.range[axis]>range[axis+2]))throw Error('Choose a key inside the sort range.');
  if(across?l===r:t===d)throw Error(across?'Select at least two data columns.':'Select at least two data rows.');
  if(across&&(table||current().tables?.some(t=>overlap(t.range,range))))throw Error('Convert the table to a range before sorting columns.');
  const auto=current().autoFilter;
  const inside=auto&&l===auto[0]&&r===auto[2]&&t===auto[1]+1&&d===auto[3];
  if(inside&&!table)state.inFilter=true;
  const records=recordsIn(range,!!table||inside);
  if(keys.some(k=>k.by==='fontColor'||k.by!=='value'&&current().rules?.length)){
    if(model.pendingRules?.length)prepareRuleWindow(model,book.index,seq(r-l+1).map(i=>l+i),records.map(record=>record.y));
    for(const {y,cells} of records)for(const c of cells)c.visual=visualStyle(c.x,y,c.style);
  }
  const compare=sortComparator(state);
  if(!across){
    records.sort(compare);rearrange(records,range,owner,state);return;
  }
  const cols=seq(r-l+1).map(i=>({y:l+i,cells:records.map(row=>row.cells[i])}));
  cols.sort(compare);
  change(()=>{
    for(const [i,column] of cols.entries()){
      for(const [j,c] of column.cells.entries())moveRecordCell(c,l+i,t+j,l+i-column.y,0);
    }
    owner.sortState=state;delete current().savedFilterRows;
  });
}
function sortRecords(range,keys,table=null,options){
  const owner=table===true?tableAt(range[0],range[1]):table;
  applySortState(owner||current(),makeSortState(range,keys,options));
}
function reapplySort(filtered=false){
  const owner=tableAt()||current();
  const state=filtered===true?owner.filterSort:owner.sortState;
  if(state)applySortState(owner,structuredClone(state));
}
function sortRange(direction){
  if(tableAt())return sortTable(tableAt(),a.x,direction);
  sortRecords(rect(),[{x:a.x,order:direction}]);
}
function sortIcons(){
  return Object.keys(iconFamilies).filter(k=>!newIconFamilies.has(k)).flatMap(k=>seq(+k[0]).map(i=>[k+':'+i,iconFamilies[k]+' · '+(i+1)]));
}
function sortPanel(){
  const table=tableAt(),saved=(table||current()).sortState;
  const area=table?[table.range[0],table.range[1],table.range[2],tableBody(table)[3]]:analysisArea(),[l,t,r,d]=area;
  const known=saved&&saved.range.every((n,i)=>n===area[i]||i===(saved.across?0:1)&&n===area[i]+1);
  const orientation=selectInput('Sort orientation',[['down','Top to bottom'],['across','Left to right']],known&&saved.across?'across':'down');
  const across=()=>orientation.value==='across';
  const headers=checkBox('Data has header row',known?saved.range[across()?0:1]!==area[across()?0:1]:table?.header!==false);
  if(table)headers.el.disabled=orientation.disabled=true;
  const sensitive=checkBox('Case sensitive',known&&saved.sensitive);
  const p=panel('Sort range '+selectionAddress(area),'Sort',()=>{
    if(!levels.length)throw Error('Choose a sort column.');
    const target=area.slice();
    target[across()?0:1]+=Number(headers.el.checked);
    const keys=levels.map(level=>{
      const {axis,order,by,custom,color,symbol}=level;
      const key={x:+axis.value,order:+order.value,by:by.value};
      if(key.by==='custom'){
        const values=custom.value.split(',').map(v=>v.trim()).filter(Boolean);
        if(values.length<2)throw Error('Enter at least two values, separated by commas.');
        key.by='value';key.list=values.join(',');
      }
      if(key.by.endsWith('Color'))key.color=color.value;
      if(key.by==='icon'){
        const [family,id]=symbol.value.split(':');key.icon={family,index:+id};
      }
      return key;
    });
    sortRecords(target,keys,table,{across:across(),sensitive:sensitive.el.checked});
  });
  p.dialog.classList.add('sort-panel');
  const levels=[],list=element('div','levels');
  function options(){
    if(!across())return columnOptions(area,headers.el.checked);
    if(d-t>10000)throw Error('Choose fewer than 10,001 rows to sort left to right.');
    return seq(d-t+1).map(i=>{
      const y=t+i,value=headers.el.checked?valueAt(l,y):'';
      return [y,'Row '+(y+1)+(value?' · '+value.slice(0,48):'')];
    });
  }
  function addLevel(prior){
    if(levels.length>=64)return;
    const choices=options(),index=prior?prior.range[across()?1:0]:choices[Math.min(choices.length-1,levels.length)][0];
    const axis=selectInput(across()?'Sort row':'Sort column',choices,index),order=selectInput('Direction',[[1,'A → Z'],[-1,'Z → A']],prior?.order||1);
    const by=selectInput('Sort on',[['value','Cell values'],['custom','Custom list'],['cellColor','Cell color'],['fontColor','Font color'],['icon','Cell icon']],prior?.list?'custom':prior?.by||'value');
    const color=textInput('Sort color',prior?.color||'#e52c45','color'),custom=textInput('Custom list',prior?.list||'');
    custom.placeholder='High, Medium, Low';
    const icons=sortIcons();
    const symbol=selectInput('Sort icon',icons,prior?.icon?prior.icon.family+':'+prior.icon.index:icons[0][0]);
    const level={axis,order,by,custom,color,symbol};
    const del=button('Remove sort column','X',()=>{levels.splice(levels.indexOf(level),1);row.remove()});del.type='button';
    const row=element('div','sort-entry');
    row.append(group(axis,by,order,del),custom,color,symbol);levels.push(level);list.append(row);
    by.onchange=()=>{
      color.hidden=!by.value.endsWith('Color');custom.hidden=by.value!=='custom';symbol.hidden=by.value!=='icon';
      const match=!color.hidden||!symbol.hidden;
      order.options[0].text=match?'First':custom.hidden?'A → Z':'As listed';
      order.options[1].text=match?'Last':custom.hidden?'Z → A':'Reverse';
    };
    by.onchange();
  }
  orientation.onchange=()=>{
    headers.row.lastChild.textContent=across()?'Data has header column':'Data has header row';
    levels.length=0;list.replaceChildren();addLevel();
  };
  headers.el.onchange=()=>{
    for(const {axis} of levels){
      const value=axis.value;
      axis.replaceChildren(...options().map(([x,title])=>new Option(title,x)));axis.value=value;
    }
  };
  if(known)for(const key of saved.keys)addLevel(key);
  if(!levels.length)addLevel();
  p.content.append(group(orientation,sensitive.row),headers.row,list,action('Add sort column',()=>addLevel(),'outline','Plus'));
  p.open(levels[0].axis);
}
