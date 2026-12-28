"use strict";
// A chartsheet holds one full-page chart linked to ranges on a worksheet.
// Treat it as a normal tab for sheet order and references. If content is
// added through a macro or an import, keep the data on an ordinary worksheet.
function chartPage(s){
  if(!s?.chartSheet||s.hidePlots||s.charts||s.plots?.length!==1||!s.plots[0].sheet||s.plots[0].sheet===s.name)return false;
  if(s.rows.some(row=>row?.some(v=>v!=null&&v!=='')))return false;
  for(const key of ['styles','tables','controls','drawings','shapes','slicers','sparklines','notes','threads','links',
    'conditions','rules','validations','merges','pivot','pivotViews','scenarios','pictures','columnStyles','rowStyles']){
    if(s[key]&&Object.keys(s[key]).length)return false;
  }
  return true;
}
function checkChartPages(tabs,warnings){
  for(const tab of tabs)if(tab.chartSheet&&!chartPage(tab)){
    delete tab.chartSheet;
    warnings?.add('chart sheets with extra content or missing data opened as worksheets');
  }
}
function chartPageName(){
  const used=new Set(book.sheets.map(t=>t.name.toLowerCase()));
  let n=1;while(used.has('chart'+n))n++;
  return 'Chart'+n;
}
function openChartPage(plot,tab=current()){
  const source=chartSource(tab,plot);
  if(!source||source.chartSheet)throw Error('Choose data from a worksheet.');
  const result={...plot,sheet:source.name,x:0,y:0,width:960,height:575};
  delete result.fromQuery;delete result.dx;delete result.dy;
  validatePlot(result);
  return result;
}
function quickChart(separate=true){
  const [l,t,r,d]=rect();
  if(current().chartSheet)throw Error('Choose a range in a worksheet first.');
  const range=l===r&&t===d?regionAround():[l,t,r,d];
  if(range[0]===range[2]&&range[1]===range[3]&&numberAt(l,t)===null)throw Error('Select numeric data before inserting a chart.');
  const p=proposeChart(range,'column');
  if(range[0]===range[2]&&range[1]===range[3])Object.assign(p,{l,t,r,d,category:false,header:false,byRow:false});
  validatePlot(p);
  const table=tableAt(l,t);
  if(table&&table.range.every((v,i)=>v===range[i])){
    p.table=table.name;p.d=tableBody(table)[3];p.header=table.header!==false;
  }
  if(!separate){savePlot(p);return}
  add({...sheet(chartPageName()),chartSheet:true,plots:[openChartPage(p)]});
  focusGrid();
}
function showChartGrid(){
  const s=current();
  if(!s.chartSheet)return;
  change(()=>{
    delete s.chartSheet;
    Object.assign(s.plots[0],{x:1,y:1,width:720,height:410});
  },true);
  focusPlot(0);
}
function chartPageKeys(e){
  if(!menu.hidden||e.isComposing)return;
  const key=e.key,cmd=cmdKey(e);
  const act=fn=>{e.preventDefault();attempt(fn)};
  if(cmd&&['PageDown','PageUp'].includes(key)){
    const step=key==='PageDown'?1:-1;
    let i=book.index+step;
    while(book.sheets[i]?.hidden)i+=step;
    if(book.sheets[i])act(()=>switchTo(i));
    return;
  }
  if(cmd&&['z','y'].includes(key.toLowerCase()))return act(()=>
    $(key.toLowerCase()==='y'||e.shiftKey?'redo':'undo').click());
  if(key==='F11'&&e.shiftKey&&!e.altKey&&!cmd)return act(()=>$('add').click());
  if(e.target!==$('chartStage')||cmd||e.altKey)return;
  if(key==='Enter'||key==='F2')return act(()=>chartDialog(0));
  if(key==='Escape')return act(()=>$('tabs').querySelector('.on')?.focus());
}
function showChartPage(s){
  let stage=$('chartStage');
  if(!stage){
    stage=element('section','chart-stage');stage.id='chartStage';stage.tabIndex=0;
    stage.onkeydown=chartPageKeys;view.append(stage);
  }
  const p=linkedPlot(s,s.plots[0]),address=chartAddress(p);
  const title=plotKinds.find(([k])=>k===p.kind)[1]+' chart';
  stage.setAttribute('aria-label',s.name+' · '+title);
  const bar=element('div','chart-page-bar');
  const home=action(address,()=>goTo(address),'chart-page-source','Table');
  home.title='Go to data · '+address;home.setAttribute('aria-label',home.title);
  const edit=action('Edit chart',()=>chartDialog(0),'outline','SquarePen');
  const move=action('Move chart',()=>sendChart(0),'outline','ArrowRight');
  const more=button('Chart options','Ellipsis',el=>chartMenu(el,0));
  const undoBtn=button('Undo','Undo2',()=>$('undo').click()),redoBtn=button('Redo','Redo2',()=>$('redo').click());
  undoBtn.className='page-history';redoBtn.className='page-history';
  bar.append(undoBtn,redoBtn,element('span','chart-page-kind',title),home,element('div','grow'),move,edit,more);
  const panel=element('div','chart-page-body');
  stage.replaceChildren(bar,panel);updateUndo();
  const scale=zoom/100;
  const w=Math.max(276,Math.floor(panel.clientWidth/scale)),h=Math.max(200,Math.floor(panel.clientHeight/scale));
  const svg=plotSVG(p,plotData(s,p),w,h);
  svg.ondblclick=()=>attempt(()=>chartDialog(0));
  svg.oncontextmenu=e=>{e.preventDefault();e.stopPropagation();chartMenu(more,0)};
  panel.append(svg);
}
