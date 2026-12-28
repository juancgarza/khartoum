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
