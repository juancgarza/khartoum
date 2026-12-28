"use strict";
const statusKey='khartoum.status.v1';
const statusMetrics=[
  ['average','Average'],['count','Count'],['numbers','Numerical count'],
  ['min','Min'],['max','Max'],['sum','Sum']
];
const defaultMetrics=['average','count','sum'];
function loadStatusMetrics(){
  try{
    const keys=JSON.parse(localStorage.getItem(statusKey));
    if(Array.isArray(keys))return statusMetrics.filter(([key])=>keys.includes(key)).map(([key])=>key);
  }catch{}
  return defaultMetrics;
}
let visibleMetrics=loadStatusMetrics();
const sheetCountKey='khartoum.sheet-count.v1';
let showSheetCount=false;
try{showSheetCount=localStorage.getItem(sheetCountKey)==='1'}catch{}
function sheetCountMenu(){
  popup($('sheetCount'),book.sheets.flatMap((s,i)=>s.hidden?[]:[
    [s.name,()=>{if(i!==book.index)switchTo(i);openNavigation();navigationPane.reset()},s.chartSheet?'ChartColumn':'Sheet']
  ]));
}
function sheetNumberStatus(){
  const count=$('sheetCount');
  count.hidden=!showSheetCount;
  if(!showSheetCount)return;
  const tabs=book.sheets.filter(s=>!s.hidden);
  const label='Sheet '+(tabs.indexOf(current())+1)+' of '+tabs.length;
  count.textContent=label;count.setAttribute('aria-label',label+' · Open Navigation');
}

// Only the worksheet knows about filtered rows, disjoint selections and
// protection. Give Blood the visible numeric values in worksheet order.
// Avoid formatting every cell in a full-column selection or walking blanks.
function selectionStats(single=false){
  const s=current(),mask=activeAreas(),[l,t,r,d]=mask?.bounds||selectionLimits();
  const stats={},values=[];
  if(s.chartSheet||!single&&l===r&&t===d)return stats;
  let count=0;
  function add(x,y){
    if(gridState.y?.hidden(y)||gridState.x?.hidden(x)||!selectableCell(s,x,y))return;
    const v=model.getCell(book.index,y+1,x+1);
    if(!v?.type)return;
    count++;
    if(v.type===1)values.push(Number(v.text));
  }
  if(mask){
    for(const id of mask.ids)add(id%maxCols,Math.floor(id/maxCols));
  }else if((r-l+1)*(d-t+1)<=8192){
    for(let y=t;y<=d;y++)for(let x=l;x<=r;x++)add(x,y);
  }else{
    for(const y of dataRows()){
      if(y<t||y>d)continue;
      for(const c of model.getColumnsWithData(book.index,y+1))if(c>l&&c<=r+1)add(c-1,y);
    }
  }
  if(!count)return stats;
  stats.count=count;
  const n=stats.numbers=values.length;
  if(!n)return stats;
  const bytes=(n+4)*8,start=engine.blood_alloc(bytes,16)>>>0;
  if(!start)return stats;
  try{
    new Float64Array(engine.memory.buffer,start,n).set(values);
    const out=start+n*8;
    if(engine.summarize_selection(start,n,out,4)){
      [stats.sum,stats.average,stats.min,stats.max]=new Float64Array(engine.memory.buffer,out,4);
    }
    return stats;
  }finally{engine.blood_free(start,bytes)}
}
function statusNumber(n){
  if(!Number.isFinite(n))return '#NUM!';
  const size=Math.abs(n);
  return size!==0&&(size<1e-6||size>=1e12)?n.toExponential(6):
    n.toLocaleString(book.region||'en-US',{maximumFractionDigits:6});
}
async function copyStatusNumber(label,n,note){
  const text=String(n);
  // A summary is a value, not a range or a link to the active cell.
  clipboard={summary:true,token:newDocumentId(),source:{name:label},text,widths:[100],
    cells:[[{x:0,y:0,v:text,literal:text,number:n,style:{}}]]};
  paintSelection();
  let message;
  try{
    await navigator.clipboard.writeText(text);
    message=label+' copied · '+text;
  }catch{message='Copied in Khartoum · Choose Edit → Paste to insert '+text}
  if(note)note.textContent=message;
  else{notice(message);focusGrid()}
}
function metricButton(label,key,n,note){
  const text=statusNumber(n),b=button('Copy '+label+' '+text,'',()=>copyStatusNumber(label,n,note));
  b.type='button';b.dataset.metric=key;b.disabled=!Number.isFinite(n);
  if(!note)b.append(element('span','',label));
  b.append(element('strong','',text));
  if(note)b.insertAdjacentHTML('beforeend',icon('Copy'));
  if(!b.disabled)b.title='Copy '+label+' · '+String(n);
  return b;
}
function renderStatusBar(inputStatus,mask){
  sheetNumberStatus();
  const el=$('stats'),chart=current().chartSheet;
  const results=chart||!visibleMetrics.length?{}:selectionStats();
  const info=chart?'Chart sheet':[inputStatus,mask?mask.ids.length.toLocaleString('en-US')+' selected':'',
    !results.count&&validationHint(a.x,a.y)].filter(Boolean).join(' · ');
  el.replaceChildren();
  if(info){
    const state=element('span','status-message',info);state.title=info;el.append(state);
  }
  if(!results.count)return;
  const list=element('span','status-values');
  for(const [key,label] of statusMetrics){
    if(visibleMetrics.includes(key)&&results[key]!=null)list.append(metricButton(label,key,results[key]));
  }
  el.append(list);
  const more=button('Status bar options','SlidersHorizontal',statusPanel);
  more.type='button';more.className='status-more';more.setAttribute('aria-haspopup','dialog');
  more.title='Status bar · '+statusMetrics.filter(([k])=>results[k]!=null)
    .map(([k,name])=>name+' '+statusNumber(results[k])).join(' · ');
  el.append(more);
}
function statusPanel(){
  const values=selectionStats(true),checks=new Map();
  const number=checkBox('Sheet number',showSheetCount);
  const ui=panel('Status bar','Apply',()=>{
    showSheetCount=number.el.checked;
    try{localStorage.setItem(sheetCountKey,showSheetCount?'1':'0')}catch{}
    visibleMetrics=Array.from(checks).filter(([,el])=>el.checked).map(([key])=>key);
    try{localStorage.setItem(statusKey,JSON.stringify(visibleMetrics))}catch{}
    highlight();
  });
  ui.dialog.classList.add('status-panel');
  const range=element('strong','status-range',$('address').value);
  const rows=element('div','metric-rows');
  const note=element('p','status-hint','Select a result to copy its full value. Check the items to show below the grid.');
  note.setAttribute('role','status');
  for(const [key,label] of statusMetrics){
    const check=checkBox(label,visibleMetrics.includes(key));
    checks.set(key,check.el);
    const v=values[key];
    rows.append(group(check.row,v==null?element('span','metric-none','—'):metricButton(label,key,v,note)));
  }
  ui.content.append(group(range,element('span','caption','Visible cells')),rows,number.row,note);
  ui.footer.prepend(action('Use defaults',()=>{
    number.el.checked=false;
    for(const [key,el] of checks)el.checked=defaultMetrics.includes(key);
  }));
  ui.open(checks.get('average'));
}
