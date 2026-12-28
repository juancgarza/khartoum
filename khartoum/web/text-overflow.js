"use strict";
// A long label can extend into empty neighbours without changing the hit
// targets, cell width or content. Use model widths instead of measuring the
// mounted grid: it can be zoomed and may have a frozen column between panes.
let textWidthContext;
function spreadLabels(tab,y,xs,cellAt,width,fixed=0,print=false){
  const claimed=new Set(),padding=print?16:22;
  const available=(x,k)=>{
    if(k<0||k>=xs.length||claimed.has(k)||(xs[k]<fixed)!==(x<fixed))return false;
    const node=cellAt(k);
    return node&&!node.hidden&&!node.style.visibility&&!node.style.background&&!node.style.boxShadow&&
      !tab.rows[y]?.[xs[k]]&&!node.textContent&&!node.classList.contains('merged')&&
      !node.classList.contains('table-cell')&&!node.querySelector('svg,img,input,button');
  };
  for(let j=0;j<xs.length;j++){
    const x=xs[j],td=cellAt(j);
    if(!td)continue;
    const span=td.firstElementChild;
    if(td.classList.contains('text-across')){
      td.classList.remove('text-across');
      td.style.removeProperty('--borrow');td.style.removeProperty('--back');
    }
    if(td.classList.contains('aligned-text')){
      if(!span?.textContent||td.style.visibility||tab.styles[ref(x,y)]?.align!=='centerContinuous'||td.classList.contains('merged'))continue;
      // Center across adjacent, identically aligned blank cells. They stay
      // independently selectable and never acquire the anchor's value.
      let extra=0;
      for(let k=j+1;k<xs.length;k++){
        const next=xs[k],node=cellAt(k);
        if(next!==xs[k-1]+1||(next<fixed)!==(x<fixed)||!node||node.style.visibility||node.textContent||
          tab.rows[y]?.[next]||tab.styles[ref(next,y)]?.align!=='centerContinuous'||node.classList.contains('merged'))break;
        extra+=width(next);claimed.add(k);
      }
      if(extra){
        td.classList.add('text-across');
        td.style.setProperty('--borrow',extra+'px');td.style.setProperty('--back','0px');
      }
      continue;
    }
    if(!span||span.tagName!=='SPAN'||!span.textContent||span.classList.contains('wrapped')||td.style.visibility||
      td.childElementCount!==1||td.matches('.merged,.table-cell,.num,.err,.show-formula,.spark,.noted,.linked,.invalid-entry')||
      model.getCellType(book.index,y+1,x+1)!==2)continue;
    const align=td.style.textAlign||'left';
    if(!['left','right','center'].includes(align))continue;
    const own=width(x)-padding-1,text=span.textContent;
    const size=parseFloat(td.style.fontSize)||13;
    const runs=tab.runs?.[ref(x,y)];
    if(!runs&&text.length*size*1.15<own)continue;
    const ctx=textWidthContext??=document.createElement('canvas').getContext('2d');
    const font=td.style.fontFamily||(document.documentElement.dataset.face==='sans'?'Arial':'OpenMono, monospace');
    ctx.font=(td.style.fontWeight||'400')+' '+size+'px '+font;
    let required=0;
    if(runs){
      let from=0;
      for(const {end,style} of runs){
        ctx.font=(style.italic?'italic ':'')+(style.bold?'700':td.style.fontWeight||'400')+' '+(style.size||size)+'px '+(style.font||font);
        required+=ctx.measureText(text.slice(from,end)).width;
        from=end;
        if(end>=2048)break;
      }
    }else required=ctx.measureText(text.slice(0,2048)).width;
    const needed=Math.ceil(required)-own+2;
    if(needed<=0)continue;
    function borrow(direction){
      let total=0;
      for(let k=j+direction;total<needed&&available(x,k);k+=direction){
        if(Math.abs(xs[k]-xs[k-direction])!==1)break;
        total+=width(xs[k]);claimed.add(k);
      }
      return total;
    }
    let before=align==='left'?0:borrow(-1),after=align==='right'?0:borrow(1);
    if(align==='center')before=after=Math.min(before,after);
    if(!before&&!after)continue;
    td.classList.add('text-across');
    td.style.setProperty('--borrow',before+after+'px');
    td.style.setProperty('--back',-before+'px');
  }
}
function gridTextOverflow(s,g){
  for(const [y,tr] of g.byRow)if(!tr.hidden)
    spreadLabels(s,y,g.columns,j=>tr.cells[j+1],x=>g.x.size(x),g.x.fixed);
}
