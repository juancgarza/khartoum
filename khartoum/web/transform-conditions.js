'use strict';
function transformConditions(body,frame,first,previous){
  const {columns}=frame,{args=[],fields=[],mode,op}=previous;
  const list=element('div','query-branches'),entries=[];
  const fallback=transformValueInput('Otherwise',op==='cases'?args.at(-1):args[2]??'',columns);
  const extra=action('Add condition',()=>{
    const last=entries.at(-1);
    const item=add(last.column.value,last.operator.value);
    arrange();item.column.focus();
  },'outline','Plus');
  function arrange(){
    for(const [index,row] of entries.entries()){
      const n=index+1;
      row.node.setAttribute('aria-label','Condition '+n);
      row.title.textContent=(index?'Else if':'If')+'  ·  '+n;
      row.up.disabled=!index;row.down.disabled=index===entries.length-1;
      row.remove.disabled=entries.length===1;
      row.up.setAttribute('aria-label','Move condition '+n+' up');
      row.down.setAttribute('aria-label','Move condition '+n+' down');
      row.remove.setAttribute('aria-label','Remove condition '+n);
    }
    list.replaceChildren(...entries.map(row=>row.node));
    extra.disabled=entries.length>=64;
  }
  function add(name,kind,compare,then){
    const node=element('div','query-branch');node.setAttribute('role','group');
    const column=selectInput('Column',columns,name),operator=selectInput('Condition',transformTests,kind||'eq');
    const sample=frame.cells.find((v,i)=>i%columns.length===columns.indexOf(name)&&v&&v[0]!=='e');
    const match=transformValueInput('Compare with',compare??(sample?.[0]==='b'?'b1':sample?.[0]||'s'));
    const result=transformValueInput('Then',then??'s',columns);
    function update(){match.field.hidden=['empty','present','error','valid'].includes(operator.value)}
    operator.onchange=update;update();
    const replace=delta=>{
      const index=entries.indexOf(row),next=index+delta;
      entries.splice(index,1);
      if(delta)entries.splice(next,0,row);
      arrange();entries[Math.min(next,entries.length-1)].column.focus();
    };
    const up=action('',()=>replace(-1),'outline','ArrowUp');
    const down=action('',()=>replace(1),'outline','ArrowDown');
    const remove=action('',()=>replace(0),'outline','X');
    const title=element('strong'),bar=group(title,element('div','grow'),up,down,remove);
    node.append(bar,labelled('Column',[column]),labelled('Condition',[operator]),match.field,result.field);
    const row={node,column,operator,up,down,remove,title,
      read:()=>[column.value,operator.value,match.field.hidden?'':match.value(),result.value()]};
    entries.push(row);
    return row;
  }
  if(op==='cases'){
    if(args.length<5||args.length%4!==1)throw Error('Check the conditional column in Advanced M.');
    for(let i=0;i<args.length-1;i+=4)add(...args.slice(i,i+4));
  }else add(fields[0]||first,mode,args[0],args[1]);
  arrange();
  body.append(element('small','','The first match sets the value. Use the arrows to change the order.'),
    list,group(extra),fallback.field);
  return ()=>{
    const cases=entries.map(row=>row.read()),otherwise=fallback.value();
    if(cases.length===1){
      const [field,mode,compare,result]=cases[0];
      return {op:'if',fields:[field],mode,args:[compare,result,otherwise]};
    }
    return {op:'cases',fields:[...new Set(cases.map(v=>v[0]))],args:[...cases.flat(),otherwise]};
  };
}
