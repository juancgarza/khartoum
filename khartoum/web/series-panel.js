"use strict";
function seriesDialog(){
  requireRectangle();
  const [l,t,r,d]=rect(),firstDate=fillDateAt(l,t);
  const range=textInput('Fill range',selectionAddress()),direction=selectInput('Series in',
    [['columns','Columns'],['rows','Rows']],d-t>=r-l?'columns':'rows');
  const kind=selectInput('Series type',[['linear','Linear'],['growth','Growth'],['date','Date'],['auto','AutoFill']],
    firstDate?'date':model.getCellType(book.index,t+1,l+1)===2?'auto':'linear');
  const unit=selectInput('Date unit',[['day','Day'],['weekday','Weekday'],['month','Month'],['end','End of month'],['year','Year']]);
  const step=textInput('Step value','1'),stop=textInput('Stop value');
  const trend=checkBox('Trend'),date=labelled('Date unit',[unit]),values=group(labelled('Step value',[step]),labelled('Stop value',[stop]));
  const hint=element('small'),preview=element('div','series-preview'),label=element('small','series-status');
  const ui=panel('Series','Fill',()=>{
    const options=read();
    if(options.kind==='auto'){
      const [x,y,u,v]=options.range;
      if(options.down?y===v:x===u)throw Error('Include both starting cells and empty cells to fill.');
      let n=1;
      const span=options.down?v-y+1:u-x+1;
      while(n<span&&(options.down?raw(x,y+n):raw(x+n,y)))n++;
      if(n===span)throw Error('Include empty cells to fill after the starting data.');
      const src=options.down?[x,y,u,y+n-1]:[x,y,x+n-1,v];
      fillRange(src,options.range);selectRect(options.range);return;
    }
    applySeries(seriesPlan(options));
  });
  ui.dialog.classList.add('series-dialog');
  label.setAttribute('role','status');
  function read(){
    const down=direction.value==='columns',type=kind.value;
    return {range:rangeOf(range.value),kind:type,down,step:step.value,unit:unit.value,
      trend:!trend.el.disabled&&trend.el.checked,stop:stop.disabled?'':stop.value};
  }
  let timer;
  function update(){
    clearTimeout(timer);
    preview.replaceChildren();ui.message.textContent='';label.textContent='';
    const type=kind.value,auto=type==='auto';
    date.hidden=type!=='date';
    trend.el.disabled=type==='date'||auto;trend.row.hidden=trend.el.disabled;
    preview.hidden=values.hidden=auto;
    step.disabled=stop.disabled=auto||!trend.el.disabled&&trend.el.checked;
    stop.placeholder=type==='date'?'YYYY-MM-DD':'Optional';
    hint.textContent=auto?'Extend the starting pattern in the selected range, as with the fill handle.':
      step.disabled?'Keep the starting values. Fit a '+(type==='linear'?'straight line':'growth curve')+' through them and fill the remaining cells.':
      'Select the first cell and the cells to fill, or choose one cell and enter a stop value.';
    if(auto)return;
    timer=setTimeout(()=>{
      if(!ui.dialog.open)return;
      try{
        const {edits,overwritten,dest}=seriesPlan(read());
        for(const {x,y,v,style} of edits.slice(0,6)){
          const tag=element('span');
          tag.append(element('code','',ref(x,y)),element('b','',renderedValue(v,+v,style)));
          preview.append(tag);
        }
        label.textContent=selectionAddress(dest)+' · '+edits.length.toLocaleString('en-US')+(edits.length===1?' cell':' cells')+
          (overwritten?' · '+overwritten.toLocaleString('en-US')+' existing entries will be replaced':'');
      }catch(e){label.textContent=e.message}
    },175);
  }
  kind.oninput=()=>{if(kind.value==='growth'&&step.value==='1')step.value='2';else if(kind.value!=='growth'&&step.value==='2')step.value='1'};
  ui.content.append(group(labelled('Fill range',[range]),labelled('Series in',[direction])),
    group(labelled('Type',[kind]),date,trend.row),values,hint,preview,label);
  ui.content.oninput=update;
  update();ui.open(range);
}
