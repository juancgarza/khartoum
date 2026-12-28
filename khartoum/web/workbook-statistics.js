'use strict';
// Count the sparse inputs, array results and cell formats. A single blank
// cell at XFD1048576 must never cause a rectangular worksheet scan.
function sheetFootprint(index,includeFormats=true){
  const s=book.sheets[index],inputs=model.inputs[index],cells=model.results[index].cells;
  const bounds={x:0,y:0};
  const extend=(x,y)=>{bounds.x=Math.max(bounds.x,x);bounds.y=Math.max(bounds.y,y)};
  const add=key=>extend(key%maxCols,Math.floor(key/maxCols));
  let formulas=0,spillCells=0;
  for(const [key,raw] of inputs){add(key);if(raw.startsWith('='))formulas++}
  for(const [key,entry] of cells){
    if(!inputs.has(key)){add(key);if(entry.array)spillCells++}
  }
  for(const table of s.tables||[])extend(table.range[2],table.range[3]);
  for(const group of s.sparklines||[])for(const item of group.series)extend(...position(item.address));
  for(const merge of s.merges||[])extend(merge[2],merge[3]);
  for(const k of ['links','notes','threads','pictures'])for(const addr of Object.keys(s[k]||{}))extend(...position(addr));
  const content={...bounds};
  if(includeFormats)for(const addr of Object.keys(s.styles))extend(...position(addr));
  return {last:bounds,content,inputs:inputs.size,formulas,spillCells};
}
function workbookCounts(){
  const columns=['Metric','This sheet','Workbook'],rows=[];
  const tabs=book.sheets.map((s,i)=>{
    const {inputs,formulas,spillCells,last}=sheetFootprint(i);
    return {
      cells:inputs,formulas,spillCells,last,tables:s.tables?.length,pivots:sheetPivots(s).length,
      plots:(s.plots?.length||0)+(s.charts?budgetPlotDefinitions().length:0),
      images:(s.drawings?.length||0)+Object.keys(s.pictures||{}).length,
      shapes:s.shapes?.length,controls:s.controls?.length,slicers:s.slicers?.length,
      threads:Object.keys(s.threads||{}).length,notes:Object.keys(s.notes||{}).length,
      formats:Object.keys(s.styles).length,links:s.workbookSource?1:0,validations:s.validations?.length,
      names:book.names?.filter(entry=>entry.scope===i).length
    };
  });
  const one=tabs[book.index],total=key=>tabs.reduce((n,t)=>n+(t[key]||0),0);
  const item=(label,key)=>rows.push([label,one[key]||0,total(key)]);
  const {x,y}=one.last;
  rows.push(['Last cell',current().chartSheet?null:displayedAddress([x,y,x,y]),null]);
  rows.push(['Sheets',null,tabs.length],['Hidden sheets',null,book.sheets.filter(s=>s.hidden).length]);
  for(const [label,key] of [
    ['Cells with data','cells'],['Formulas','formulas'],['Additional array cells','spillCells'],
    ['Tables','tables'],['PivotTables','pivots'],['Charts','plots'],['Images','images'],
    ['Shapes','shapes'],['Form controls','controls'],['Slicers and timelines','slicers'],
    ['Comment threads','threads'],['Notes','notes'],['Validation rules','validations'],
    ['Cell formats','formats'],['Linked source sheets','links']
  ])item(label,key);
  rows.push(['Defined names',one.names||0,book.names?.length||0],
    ['Named styles',null,Math.max(0,(book.cellStyles?.length||0)-1)],
    ['External link groups',null,workbookLinkGroups().length],
    ['Query plans',null,book.transforms?.length||0],
    ['Macros',null,book.macros?.length||0]);
  return {columns,rows,tabs};
}
function countLabel(n){
  if(n==null)return '—';
  return typeof n==='number'?n.toLocaleString(book.region||'en-US'):n;
}
function statisticsPanel(){
  const {columns,rows,tabs}=workbookCounts(),ui=panel('Workbook statistics','Done');
  ui.dialog.classList.add('statistics-panel');
  ui.footer.querySelector('button').remove();
  const name=element('strong','statistics-name',current().name);
  const list=element('div','statistics-scroll'),table=element('table','statistics-table');
  list.tabIndex=0;list.setAttribute('role','region');list.setAttribute('aria-label','Worksheet and workbook counts');
  table.setAttribute('aria-label','Workbook statistics');
  const header=table.createTHead().insertRow(),body=table.createTBody();
  for(const col of columns){const th=element('th','',col);th.scope='col';header.append(th)}
  for(const [label,here,total] of rows){
    const tr=body.insertRow(),th=element('th','',label);th.scope='row';tr.append(th);
    const td=tr.insertCell();
    if(label==='Last cell'&&here){
      const {x,y}=tabs[book.index].last;
      const to=action(here,()=>{select(x,y);ui.dialog.close()});
      to.title='Go to last cell';
      to.disabled=gridState.x.hidden(x)||gridState.y.hidden(y)||!selectableCell(current(),x,y);
      td.append(to);
    }else td.textContent=countLabel(here);
    tr.insertCell().textContent=countLabel(total);
  }
  list.append(table);
  const help=element('small','','Cells with data include formula inputs. Array results are counted separately. The last cell includes explicit cell formats. Workbook totals include hidden sheets.');
  ui.content.append(name,list,help);
  const copy=action('Copy counts',async()=>{
    const text=tsv([columns,...rows]);
    try{await navigator.clipboard.writeText(text);copy.textContent='Copied'}
    catch{
      const field=textInput('Counts to copy',text,'textarea');
      field.readOnly=true;ui.content.append(field);field.focus();field.select();
      copy.disabled=true;copy.textContent='Select and copy';
    }
  },'','Copy');
  ui.footer.prepend(copy,action('Check performance…',()=>{ui.dialog.close();workbookPerformance()}));
  ui.open(ui.ok);
}
