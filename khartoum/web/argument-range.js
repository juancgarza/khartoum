'use strict';
// This viewport shares the worksheet's sparse axes and calculated cells.
// Its selection and sheet index are local. Cancel cannot select a new
// worksheet, move a split pane, commit the editor or trigger autosave.
function pickArgumentRange(ctx,ui,input,schedule){
  const sheets=book.sheets.flatMap((s,i)=>s.hidden||s.chartSheet?[]:[[i,s.name]]);
  const select=selectInput('Worksheet',sheets,ctx.i),address=textInput('A1 range','A1');
  const extend=checkBox('Extend selection',false);
  const port=element('div','range-window'),canvas=element('div','range-scroll'),layer=element('div','range-cells');
  const output=element('code','range-formula');
  let i=ctx.i,first=[0,0],last=[0,0],xs,ys,frame,drag,cols=32,rows=400;
  function value(){
    const v=(i===ctx.i?'':quoteSheet(book.sheets[i].name)+'!')+selectionAddress(rangeOf(address.value));
    return editorFormula('='+v,ctx.x,ctx.y).slice(1);
  }
  const chooser=panel('Select range','Use range',()=>{
    // Commit and restore focus in the submit turn. A dialog's close event
    // runs later, after the user's next keystroke may already have arrived.
    const selected=value();
    chooser.dialog.close();
    restore(selected);
    return false;
  });
  chooser.dialog.classList.add('argument-range');
  chooser.heading.append(element('span','arg-target',input.getAttribute('aria-label')));
  port.tabIndex=0;port.setAttribute('role','grid');port.setAttribute('aria-readonly','true');
  port.setAttribute('aria-multiselectable','true');port.setAttribute('aria-colcount',maxCols+1);
  port.setAttribute('aria-rowcount',maxRows+1);
  output.setAttribute('aria-live','polite');
  const go=action('Go',jump,'outline');
  const toolbar=group(select,address,go);
  toolbar.classList.add('range-toolbar');
  canvas.append(layer);port.append(canvas);
  chooser.content.append(toolbar,port,group(extend.row,output));
  const onScreen=()=>book.sheets[i];
  function limits(){
    return [Math.min(first[0],last[0]),Math.min(first[1],last[1]),Math.max(first[0],last[0]),Math.max(first[1],last[1])];
  }
  function paint(){
    const area=limits();
    for(const node of layer.querySelectorAll('[role=gridcell]')){
      const x=+node.dataset.x,y=+node.dataset.y;
      node.setAttribute('aria-selected',String(inRect(x,y,area)));
      node.classList.toggle('active',x===last[0]&&y===last[1]);
    }
    const id='range-ref-'+ref(...last);
    if($(id))port.setAttribute('aria-activedescendant',id);else port.removeAttribute('aria-activedescendant');
  }
  function draw(){
    frame=0;
    const s=onScreen(),cols=xs.visible(port.scrollLeft,0),rows=ys.visible(port.scrollTop,0);
    const content=document.createDocumentFragment();
    function row(y){
      const el=element('div');el.setAttribute('role','row');el.setAttribute('aria-rowindex',y+2);
      content.append(el);return el;
    }
    function putCell(root,x,y,label,role){
      const node=element('span','',label);
      node.setAttribute('role',role);node.setAttribute('aria-colindex',x+2);
      Object.assign(node.style,{left:(x<0?0:xs.screen(x))+'px',top:(y<0?0:ys.screen(y))+'px',
        width:(x<0?xs.heading:xs.size(x))+'px',height:(y<0?ys.heading:ys.size(y))+'px'});
      const frozen=Number(x<xs.fixed)+Number(y<ys.fixed);
      node.style.zIndex=String(frozen+(x<0||y<0?3:0));
      root.append(node);return node;
    }
    const top=row(-1);
    putCell(top,-1,-1,'Row','columnheader');
    for(const x of cols)putCell(top,x,-1,col(x),'columnheader');
    for(const y of rows){
      const line=row(y);putCell(line,-1,y,String(y+1),'rowheader');
      for(const x of cols){
        const cell=model.getCell(i,y+1,x+1),style=sheetCellStyle(s,x,y),num=cell?.type===1;
        const text=renderedValue(cell?.formatted??cell?.text??'',num?+cell.text:null,style);
        const el=putCell(line,x,y,text,'gridcell');
        el.dataset.x=x;el.dataset.y=y;el.id='range-ref-'+ref(x,y);
        if(num)el.classList.add('number');
        if(style.bold||s.tables?.some(t=>t.header!==false&&y===t.range[1]&&inRect(x,y,t.range)))el.classList.add('strong');
      }
    }
    layer.replaceChildren(content);paint();
  }
  function resize(){
    const s=onScreen(),sizes={0:142},used=usedBounds(s);
    // The address space is sparse. Give the scrollbar space for the data
    // plus a margin, and extend it at the edge or on an explicit jump.
    cols=Math.min(maxCols,Math.max(cols,last[0]+5,used.x+5));
    rows=Math.min(maxRows,Math.max(rows,last[1]+20,used.y+20));
    for(const [index,n] of Object.entries(s.widths||{}))sizes[index]=Math.min(310,Math.max(65,n));
    xs=new GridAxis(cols,112,sizes,hiddenAxis(s,'x'),null,s.freezeCols||0,port.clientWidth,65,14000000);
    ys=new GridAxis(rows,30,null,hiddenGridRows(s,i),null,s.freezeRows??(s.freeze?1:0),port.clientHeight,28,14000000);
    canvas.style.width=xs.physical+'px';canvas.style.height=ys.physical+'px';
    layer.style.width=port.clientWidth+'px';layer.style.height=port.clientHeight+'px';
    port.setAttribute('aria-label',s.name+' range selection');
    draw();
  }
  function update(reveal=false){
    chooser.message.textContent='';
    address.value=selectionAddress(limits());output.textContent=value();
    if(reveal){
      if(last[0]>=cols||last[1]>=rows)resize();
      port.scrollLeft=xs.reveal(last[0],port.scrollLeft);
      port.scrollTop=ys.reveal(last[1],port.scrollTop);
      draw();
    }else paint();
  }
  function jump(){
    try{
      const area=rangeOf(address.value);first=area.slice(0,2);last=area.slice(2);
      update(true);port.focus();
    }catch(err){chooser.message.textContent=err.message}
  }
  function point(e){
    const t=document.elementFromPoint(e.clientX,e.clientY)?.closest('[role=gridcell]');
    if(t&&layer.contains(t))return [+t.dataset.x,+t.dataset.y];
  }
  port.onpointerdown=e=>{
    if(e.button!==0)return;
    const pos=point(e);if(!pos)return;
    e.preventDefault();port.focus();drag=e.pointerId;
    port.setPointerCapture(drag);
    if(!extend.el.checked&&!e.shiftKey)first=pos;
    last=pos;update();
  };
  port.onpointermove=e=>{
    if(e.pointerId!==drag)return;
    const pos=point(e);
    if(pos&&(last[0]!==pos[0]||last[1]!==pos[1])){last=pos;update()}
  };
  port.onpointerup=port.onlostpointercapture=port.onpointercancel=()=>{drag=null};
  port.onscroll=()=>{
    if(!frame)frame=requestAnimationFrame(()=>{
      const xEnd=cols<maxCols&&port.scrollLeft+port.clientWidth>=port.scrollWidth-2;
      const yEnd=rows<maxRows&&port.scrollTop+port.clientHeight>=port.scrollHeight-2;
      if(xEnd)cols+=32;
      if(yEnd)rows+=400;
      if(xEnd||yEnd)resize();else draw();
    });
  };
  port.onkeydown=e=>{
    if(e.key==='Enter'){e.preventDefault();chooser.form.requestSubmit();return}
    const step={ArrowUp:[0,-1],ArrowRight:[1,0],ArrowDown:[0,1],ArrowLeft:[-1,0]}[e.key];
    if(!step)return;
    e.preventDefault();
    last=[Math.min(maxCols-1,xs.next(last[0],step[0])),Math.min(maxRows-1,ys.next(last[1],step[1]))];
    if(!e.shiftKey&&!extend.el.checked)first=last;
    update(true);
  };
  address.onkeydown=e=>{
    if(e.key==='Enter'){e.preventDefault();jump()}
  };
  address.oninput=()=>{try{output.textContent=value()}catch{output.textContent=''}};
  select.onchange=()=>{
    i=+select.value;cols=32;rows=400;first=last=[0,0];resize();
    const entry=[xs.hidden(0)?xs.next(0,1):0,ys.hidden(0)?ys.next(0,1):0];
    first=last=entry;update(true);port.focus();
  };
  const observer=new ResizeObserver(resize);
  function restore(selected){
    chooser.dialog.onclose=null;
    observer.disconnect();cancelAnimationFrame(frame);chooser.dialog.remove();
    if(!ui.dialog.open)return;
    if(selected!=null){input.value=selected;schedule()}
    input.focus();input.select();
  }
  chooser.dialog.onclose=()=>restore();
  // If an argument is already an address, land directly on it.
  if(input.value.trim()){
    try{
      const source=canonicalFormula('='+input.value.trim(),ctx.x,ctx.y).slice(1);
      const target=sourceArea(source,ctx.i,rangeOf);
      if(sheets.some(([idx])=>idx===target.i)){
        select.value=String(i=target.i);first=target.range.slice(0,2);last=target.range.slice(2);
      }
    }catch{/* An arbitrary expression can still be replaced with a new reference. */}
  }
  chooser.open(port);resize();update(true);observer.observe(port);
}
