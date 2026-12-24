"use strict";
function element(tag,className,text){
  const el=document.createElement(tag);
  if(className)el.className=className;
  if(text!=null)el.textContent=String(text);
  return el;
}
function labelled(title,children){
  const row=element('div','field');
  row.append(element('label','caption',title),...children);
  return row;
}
function action(text,fn,className='',img=''){
  const b=button(text,img,fn);
  b.type='button';b.className=className;b.append(text);
  return b;
}
function selectInput(label,options,value){
  const el=element('select');
  el.setAttribute('aria-label',label);
  for(const option of options){
    const [val,name]=Array.isArray(option)?option:[option,option];
    el.add(new Option(name,String(val)));
  }
  if(value!=null)el.value=String(value);
  return el;
}
function textInput(label,value='',type='text'){
  const el=element(type==='textarea'?'textarea':'input');
  if(type!=='textarea')el.type=type;
  el.value=value;el.placeholder=label;el.autocomplete='off';
  el.setAttribute('aria-label',label);
  return el;
}
function checkBox(label,on=false){
  const row=element('label','check'),el=element('input');
  el.type='checkbox';el.checked=on;
  row.append(el,label);return {row,el};
}
function group(...children){
  const el=element('div','row');el.append(...children);return el;
}
function panel(title,confirm='Apply',submit=null){
  const dialog=element('dialog','panel'),form=element('form'),heading=element('h2','',title),close=button('Close','X',()=>dialog.close()),content=element('section');
  dialog.setAttribute('aria-label',title);
  close.type='button';
  const top=group(heading,element('div','grow'),close);
  const message=element('small','problem');message.setAttribute('role','alert');
  const footer=group(element('div','grow'),action('Cancel',()=>dialog.close())),ok=element('button','primary',confirm);
  if(confirm)footer.append(ok);
  form.append(top,content,message,footer);dialog.append(form);document.body.append(dialog);
  dialog.onclose=()=>{dialog.remove();if(!document.querySelector('dialog[open]'))focusGrid()};
  form.onsubmit=async e=>{
    e.preventDefault();if(ok.disabled)return;
    message.textContent='';ok.disabled=true;
    try{if(await submit?.()!==false)dialog.close()}
    catch(error){message.textContent=error?.message||String(error)}
    finally{ok.disabled=false}
  };
  const open=(focus)=>{
    dialog.showModal();
    if(focus){focus.focus();if(focus.select)focus.select()}
  };
  return {dialog,form,heading,content,footer,ok,message,open};
}
function rangeOf(text){
  const parts=text.toUpperCase().replaceAll('$','').trim().split(':');
  if(parts.length>2)throw Error('Use a single rectangular range.');
  const [x,y]=position(parts[0]),[x2,y2]=position(parts.at(-1));
  if(Math.max(x,x2)>=maxCols||Math.max(y,y2)>=maxRows)throw Error('Range must fit inside the worksheet.');
  return [Math.min(x,x2),Math.min(y,y2),Math.max(x,x2),Math.max(y,y2)];
}
let finder;
function findCells(replacing=false){
  if(finder){finder.open(replacing);return}
  const panel=element('div','floating'),query=textInput('Find'),sub=textInput('Replace with'),count=element('small','matches','Type to search');
  panel.id='finder';
  const whole=checkBox('Entire cell'),match=checkBox('Match case'),formulas=checkBox('Search formulas'),all=checkBox('All sheets');
  const close=()=>{
    panel.remove();finder=null;focusGrid();
  };
  const replaceRow=group(sub,action('Replace',()=>replace(false),'outline'),action('Replace all',()=>replace(true),'primary'));
  const toggle=button('Show or hide replacement','Replace',()=>{replaceRow.hidden=!replaceRow.hidden;replacing=!replaceRow.hidden});
  const prev=button('Previous match','ChevronUp',()=>next(-1)),forward=button('Next match','ChevronDown',()=>next(1));
  const top=group(toggle,query,count,prev,forward,button('Close search','X',close));
  let hits=[],index=-1,timer,stale=true;
  const fold=v=>match.el.checked?v:v.toLowerCase();
  const matches=v=>whole.el.checked?fold(v)===fold(query.value):fold(v).includes(fold(query.value));
  function scan(){
    clearTimeout(timer);stale=false;
    hits=[];index=-1;
    if(!query.value){count.textContent='Type to search';return}
    for(const [i,s] of book.sheets.entries()){
      if(s.hidden||!all.el.checked&&i!==book.index)continue;
      for(const [x,y,v] of calculated(s)){
        const source=s.rows[y]?.[x]??'';
        const text=formulas.el.checked?source:v;
        if(text&&matches(text))hits.push({i,x,y,text,source});
      }
    }
    hits.sort((p,q)=>p.i-q.i||p.y-q.y||p.x-q.x);
    index=hits.findIndex(hit=>hit.i===book.index&&hit.x===a.x&&hit.y===a.y);
    label();
  }
  function label(){
    count.textContent=hits.length?(index>=0?index+1+' / '+hits.length:hits.length+' found'):'No matches';
  }
  function next(direction){
    if(stale)scan();
    if(!hits.length)return;
    index=index===-1?(direction>0?0:hits.length-1):(index+direction+hits.length)%hits.length;
    const {i,x,y}=hits[index];
    if(book.index!==i)switchTo(i);
    if(gridState.y.hidden(y)||gridState.x.hidden(x))notice(ref(x,y)+' is hidden. Clear the filter or unhide the cell.');
    select(x,y);
    query.focus({preventScroll:true});label();
  }
  function replace(every){
    scan();if(!hits.length)return;
    if(!every&&index<0)return next(1);
    const targets=every?hits:[hits[index]];
    if(targets.length>blockLimit)throw Error('Narrow your search to fewer cells.');
    const pattern=query.value.replace(/[.*+?^$()|[\]\\]/g,'\\$&'),re=new RegExp(pattern,match.el.checked?'gu':'giu');
    let changed=0;
    const edits=[];
    for(const {i,x,y,source,text} of targets){
      // Replacing a displayed result must never silently destroy a formula.
      if(!source||!formulas.el.checked&&(source!==text&&!((source.startsWith("'"))&&source.slice(1)===text)))continue;
      let v=text.replace(re,()=>sub.value);
      if(v&&!formulas.el.checked&&source.startsWith("'"))v="'"+v;
      if(v!==source)edits.push({i,x,y,v});
    }
    if(edits.length)change(()=>{
      const origin=book.index;
      try{
        for(const {i,x,y,v} of edits){book.index=i;set(x,y,v);changed++}
      }finally{book.index=origin}
    });
    scan();
    notice(changed+' cell'+(changed===1?'':'s')+' replaced'+(changed<targets.length?' · Formula results and formatted values were preserved':''));
    if(!every)next(1);
  }
  function schedule(){
    stale=true;clearTimeout(timer);
    timer=setTimeout(()=>attempt(scan),120);
  }
  panel.append(top,replaceRow,group(match.row,whole.row,formulas.row,all.row));
  panel.setAttribute('aria-label','Find and replace');panel.setAttribute('role','search');
  panel.oninput=schedule;
  panel.onkeydown=e=>{
    if(e.key==='Escape'){e.preventDefault();e.stopPropagation();close()}
    if(e.key==='Enter'){e.preventDefault();attempt(()=>e.target===sub?replace(false):next(e.shiftKey?-1:1))}
  };
  document.body.append(panel);
  finder={open(show){
    replaceRow.hidden=!show;
    query.focus();query.select();schedule();
  },close,schedule};
  finder.open(replacing);
}
