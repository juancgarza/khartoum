"use strict";
// Data coordinates and drawing coordinates live on different sheets.
// Only a named table or PivotTable is allowed to change the source size.
function chartSource(tab,p,source=book){
  return p.sheet?source.sheets.find(s=>s.name===p.sheet):tab;
}
function chartAddress(p){
  return (p.sheet?quoteSheet(p.sheet)+'!':'')+selectionAddress(plotRange(p));
}
function plotPivotRange(report){
  const [x,y]=report.first,[,,r,d]=report.range;
  const l=x-Number(report.rowFields.length>0),t=Math.max(report.range[1],y-1);
  const end=report.colFields.length?report.cols.findLastIndex(c=>c.items.length===report.colFields.length):-1;
  return [l,t,end<0?r:x+end,d];
}
function chartLinks(){
  const list=[];
  for(const tab of book.sheets){
    for(const t of tab.tables||[])list.push({tab,table:t.name,label:'Table · '+t.name,
      range:[...t.range.slice(0,3),tableBody(t)[3]],header:t.header!==false,category:t.columns.length>1});
    for(const v of tab.pivotViews||[])if(!v.filterOnly)
      list.push({tab,pivot:v.name,label:'PivotTable · '+tab.name+' / '+v.name,
        range:plotPivotRange(v),header:v.first[1]>v.range[1],category:v.rowFields.length>0});
  }
  return list;
}
function linkedPlot(s,p){
  const source=chartSource(s,p);
  if(!source||!p.table&&!p.pivot)return p;
  const t=p.table&&source.tables?.find(t=>t.name===p.table);
  const report=p.pivot&&source.pivotViews?.find(v=>v.name===p.pivot);
  if(!t&&!report)return p;
  const [l,top,r,d]=t?[...t.range.slice(0,3),tableBody(t)[3]]:plotPivotRange(report);
  const result={...p,l,t:top,r,d};
  if(report){
    result.category=report.rowFields.length>0;
    result.header=report.first[1]>top;
  }
  if(!validChartShape(result)||p.fields?.some(i=>i>(p.byRow?d-top:r-l)))return p;
  return result;
}
function chartReferences(next,warnings){
  for(const tab of next.sheets){
    if(!tab.plots)continue;
    tab.plots=tab.plots.filter(p=>{
      if(p.sheet){
        const source=next.sheets.find(s=>sliceKey(s.name)===sliceKey(p.sheet));
        if(!source){warnings.add('unavailable chart references');return false}
        if(source===tab)delete p.sheet;else p.sheet=source.name;
      }
      const src=chartSource(tab,p,next);
      if(p.pivot&&!src.pivotViews?.some(r=>r.name===p.pivot)){
        delete p.pivot;warnings.add('pivot charts opened as range charts');
      }
      if(!p.byRow&&!p.pivot&&!p.fields&&!p.pairs&&!p.labelRange){
        const t=src.tables?.find(t=>t.range[0]===p.l&&t.range[1]===p.t&&t.range[2]===p.r&&
          tableBody(t)[3]===p.d&&p.header===(t.header!==false));
        if(t)p.table=t.name;
      }
      return true;
    });
  }
}
function pivotChart(){
  if(!sliceReports().length)throw Error('First create a PivotTable under Data.');
  chartDialog(-1,true);
}
function sendChart(index){
  const s=current(),original=linkedPlot(s,s.plots[index]);
  const choices=book.sheets.flatMap((t,j)=>t.hidden||s===t||t.chartSheet?[]:[[j,t.name]]);
  const dest=selectInput('Place on sheet',[...choices,[-1,'New worksheet'],[-2,'New chart sheet']],choices[0]?.[0]??-1);
  const anchor=textInput('Anchor cell','B2'),copy=checkBox('Keep the original chart',false);
  const name=textInput('New sheet name',chartPageName()),cell=labelled('Anchor cell',[anchor]),label=labelled('New sheet name',[name]);
  const msg=element('small','chart-move-note');
  const ui=panel('Move chart','Move',()=>{
    const page=+dest.value===-2;
    const [x,y,r,d]=page?[0,0,0,0]:rangeOf(anchor.value);
    if(x!==r||y!==d)throw Error('Use a single cell.');
    const title=name.value.trim();
    if(page)nameCheck(title);
    const target=book.sheets[+dest.value]||sheet(page?title:uniqueName('Chart'));
    const p=page?openChartPage(original,s):{...original,x,y},source=chartSource(s,p);
    if(source===target)delete p.sheet;else p.sheet=source.name;
    delete p.fromQuery;delete p.dx;delete p.dy;
    if(!page&&s.chartSheet){p.width=720;p.height=410}
    if(!copy.el.checked&&isRestricted(s,'objects'))throw Error('The chart is protected.');
    rememberTab();
    change(()=>{
      if(!copy.el.checked){
        if(s.chartSheet)removeActiveSheet();else s.plots.splice(index,1);
      }
      if(!book.sheets.includes(target)){
        if(book.sheets.length>=maxSheets)throw Error('This workbook already has '+maxSheets+' sheets.');
        book.sheets.push(target);
      }
      if(page)target.chartSheet=true;
      (target.plots??=[]).push(copiedChart(target,p));validateCharts(target);target.hidePlots=false;
      book.index=book.sheets.indexOf(target);
    });
    switchTo(book.index);focusPlot(target.plots.length-1);
  });
  function refresh(){
    const page=+dest.value===-2;
    cell.hidden=page;label.hidden=!page;name.disabled=!page;anchor.disabled=page;
    ui.ok.textContent=copy.el.checked?'Copy':'Move';
    msg.textContent=s.chartSheet&&!copy.el.checked?'Moving the chart also removes its old chart tab.':'';
    msg.hidden=!msg.textContent;
  }
  copy.el.onchange=refresh;dest.onchange=refresh;
  ui.content.append(group(labelled('Place on sheet',[dest]),cell,label),copy.row,msg);
  refresh();
  ui.open(dest);
}
