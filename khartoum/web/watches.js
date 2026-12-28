"use strict";
let watchTool;
function watchedCells(){
  const rows=[];
  for(const [i,s] of book.sheets.entries()){
    for(const addr of Object.keys(s.watches||{})){
      const [x,y]=position(addr);
      rows.push(auditId(i,x,y));
    }
  }
  return rows;
}
function watchCells(i,range){
  safeArea(...range);
  const [l,t,r,d]=range,s=book.sheets[i];
  if(!s||s.hidden)throw Error('Select a range on a visible sheet.');
  change(()=>{
    const watches=s.watches??={};
    for(let y=t;y<=d;y++)for(let x=l;x<=r;x++)watches[ref(x,y)]=true;
  },true);
  watchWindow();
}
function watchSelection(){
  if(!activeAreas())return watchCells(book.index,rect());
  change(()=>forAreas((x,y)=>{(current().watches??={})[ref(x,y)]=true}),true);
  watchWindow();
}
function addWatch(){
  const input=textInput('Cells to watch',sheetPrefix(current().name)+selectionAddress());
  const p=panel('Add watch','Add',()=>{
    const {i,range}=sourceArea(input.value);
    watchCells(i,range);
  });
  p.content.append(labelled('Cells to watch',[input]),element('small','','Enter an address, range, table column or defined name.'));
  p.open(input);
}
function watchWindow(){
  if(watchTool){watchTool.expand();watchTool.refresh();return}
  const w=watchTool=sheetTool('Watch window','watch-window',()=>{watchTool=null});
  const list=element('div','watch-list'),count=element('small');
  const prev=button('Previous watches','ChevronLeft',()=>{page--;w.refresh()});
  const next=button('More watches','ChevronRight',()=>{page++;w.refresh()});
  const order=selectInput('Sort watches',[['sheet','Sheet'],['address','Cell'],['value','Value'],['name','Name']],'sheet');
  const clear=action('Clear all',()=>change(()=>{for(const s of book.sheets)delete s.watches},true),'');
  const pageSize=100;
  let page=0,prior=new Map(),original=book;
  function describe(id){
    const {s,x,y,i,label,addr}=auditPoint(id),cell=model.getCell(i,y+1,x+1);
    const formula=s.hidden?'':auditSource(id);
    const value=s.hidden?'Hidden':cell?renderedValue(cell.formatted,cell.type===1?+cell.text:null,s.styles[addr]||EMPTY_STYLE):'';
    return {id,x,y,i,label,addr,s,formula,value,cell};
  }
  const on=action('Watch selection',watchSelection,'primary','Plus');
  const bar=group(on,action('Add watch…',addWatch,'outline'),flexSpace(),order);
  w.content.append(bar,list,group(count,prev,next,flexSpace(),clear));
  const collator=new Intl.Collator(undefined,{numeric:true,sensitivity:'base'});
  order.onchange=()=>{page=0;w.refresh()};
  w.refresh=()=>{
    if(original!==book){original=book;prior=new Map();page=0}
    const ids=watchedCells();
    list.replaceChildren();
    const named=new Map();
    if(book.names?.length){
      for(const name of book.names)if(!name.hidden){
        try{
          const {i,range:[x,y,r,d]}=sourceArea(name.formula,name.scope??0);
          if(r===x&&d===y)named.set(auditId(i,x,y),name.name);
        }catch{}
      }
    }
    const mode=order.value;
    if(mode==='sheet')ids.sort((a,b)=>a-b);
    if(mode==='address')ids.sort((a,b)=>a%tabStride-b%tabStride||a-b);
    if(mode==='name')ids.sort((a,b)=>collator.compare(named.get(a)||'~',named.get(b)||'~')||a-b);
    if(mode==='value'){
      const values=new Map(ids.map(id=>{const {s,value,cell}=describe(id);return [id,!s.hidden&&cell?.type===1?+cell.text:value]}));
      ids.sort((a,b)=>{
        const x=values.get(a),y=values.get(b);
        return (typeof x==='number'&&typeof y==='number'?x-y:collator.compare(x,y))||a-b;
      });
    }
    const n=ids.length;
    page=Math.max(0,Math.min(Math.ceil(n/pageSize)-1,page));
    prev.hidden=next.hidden=n<=pageSize;
    prev.disabled=!page;next.disabled=(page+1)*pageSize>=n;
    clear.disabled=!n;
    count.textContent=n>pageSize?(page*pageSize+1)+'–'+Math.min(n,(page+1)*pageSize)+' of '+n:
      n+' cell'+(n===1?'':'s')+' · '+book.name;
    if(!n)list.append(element('small','watch-empty','Select cells on any sheet and choose Watch selection to follow their results here.'));
    const changed=new Map();
    for(const id of ids.slice(page*pageSize,(page+1)*pageSize)){
      const {s,x,y,i,label,addr,formula,value,cell}=describe(id);
      const row=element('div','watch-row'),jump=button('Go to '+label,'',()=>jumpAuditCell(id));
      jump.disabled=!!s.hidden||!selectableCell(s,x,y);
      const name=named.get(id),title=element('span','watch-ref',s.name+'!'+addr);
      if(!s.hidden&&name)title.append(element('small','',name));
      const output=element('strong',!s.hidden&&cell?.type===16?'fault':'',value===''?'(empty)':value);
      if(model.pendingCalculation?.has(id))output.classList.add('waiting');
      else if(prior.has(id)&&prior.get(id)!==value)output.classList.add('changed');
      changed.set(id,value);
      jump.append(title,output);
      if(formula)jump.append(element('code','',formula));
      jump.title=label+' · '+value+(formula?'\n'+formula:'');
      const remove=button('Remove watch '+label,'X',()=>change(()=>{
        delete book.sheets[i].watches[addr];
        if(!Object.keys(book.sheets[i].watches).length)delete book.sheets[i].watches;
      },true));
      row.append(jump,remove);
      list.append(row);
    }
    prior=changed;
    w.fit();
  };
  w.refresh();
}
