'use strict';
// Only offer a live PivotTable when the entire source and the exact
// calculation can be represented. Otherwise keep an explicit snapshot.
function analysisPivotReason(data,plan,report){
  const {input}=data;
  if(!plan.by||plan.by===plan.field)return 'A PivotTable needs separate group and value columns.';
  if(input.hidden||input.hiddenCols||input.table?.header===false)return 'The snapshot keeps just the visible data.';
  if(!['sum','average','min','max'].includes(plan.aggregate)||plan.filter_field||plan.period!=='exact')
    return 'Use a snapshot to keep this calculation and filter.';
  if(report.groups!==report.items.length||!report.groups)return 'Use a snapshot to keep only the groups shown.';
  if(report.items.some(g=>!g.label||!g.used))return 'Use a snapshot to preserve empty groups.';
  if(model.calculationMode!=='auto'||model.pendingCalculation?.size)return 'Recalculate in automatic mode to insert a PivotTable.';
  return '';
}
function analysisStyle(data,plan){
  if(!plan.field)return {numFmt:'#,##0'};
  const n=data.frame.columns.indexOf(plan.field);
  const {i,xs}=data.input,source=book.sheets[i],x=xs[n];
  const y=data.rows.find((_,j)=>data.frame.cells[j*xs.length+n]?.startsWith('n'));
  const mask=y==null?'':decimalFormat(sheetCellStyle(source,x,y));
  return analysisMaskStyle(mask,plan.aggregate);
}
function analysisMaskStyle(mask,aggregate){
  // Preserve currency/percent symbols without suppressing a fractional
  // average under an integer-only number format.
  if(!mask||mask==='@'||mask.toLowerCase()==='general')return {};
  if(!['average','median'].includes(aggregate)||mask.includes('.'))return {numFmt:mask};
  if(!/[%$€£¥]/.test(mask))return {};
  // Keep literals, conditions and color codes intact when adding cents.
  const numFmt=mask.replace(/"[^"]*"|\\.|_.|\*.|\[[^\]]+\]|[#0][#,0]*/g,
    token=>/^[#0]/.test(token)?token+'.00':token);
  return numFmt.length<=240?{numFmt}:{};
}
function analysisDisplay(raw,style){
  const value=analysisNumber(raw);
  if(value==null)return '—';
  const standard=value.toLocaleString('en-US',{maximumFractionDigits:6});
  return renderedValue(standard,value,style)||standard;
}
function analysisPlot(plan,kind,range,x,pivot){
  const [l,t,r,d]=range;
  const title=agentText(analysisTitle(plan),250);
  const plot={...defaultPlot,kind,x,y:1,l,t,r,d,title,width:560,height:328,
    ...(pivot?{pivot}:{}),legend:false,labels:d-t<=8};
  validatePlot(plot);
  return plot;
}
function analysisEnsureCurrent(data){
  const old=data.input,tab=book.sheets[old.i];
  const table=old.table&&tab?.tables?.find(t=>t.name===old.table.name);
  if(!tab||old.table&&!table)throw Error('The source changed. Reopen Analyze Data.');
  const fresh=analysisSnapshot(profileSheetSource(old.i,old.range,{table}));
  if(!sameAgentData(data.frame,fresh.frame)||!sameAgentData(data.rows,fresh.rows)||
    !sameAgentData(old.xs,fresh.input.xs)||old.hidden!==fresh.input.hidden||old.hiddenCols!==fresh.input.hiddenCols)
    throw Error('The source changed. Reopen Analyze Data to update the answer.');
}
function insertAnalysisSnapshot(data,plan,report,kind){
  analysisEnsureCurrent(data);
  const typed=report.items.map(group=>[
    !plan.by?'sAll rows':group.label||'s(blank)',group.value,'n'+group.members.length
  ]);
  if(!typed.length)throw Error('There are no matching groups to insert.');
  const result={columns:transformColumns([analysisGroupName(plan)||'Group',analysisMeasure(plan),'Rows']),
    typed,rows:typed.map(row=>row.map(transformText))};
  const dest=sheet(uniqueName('Analysis'),queryRows(result));
  queryStyle(dest,result);dest.freezeRows=1;
  const style=analysisStyle(data,plan);
  for(const i of typed.keys())dest.styles[ref(1,i+1)]={...style};
  if(plan.by&&report.items.some(g=>g.used))dest.plots=[analysisPlot(plan,kind,[0,0,1,typed.length],4)];
  // Source metadata belongs outside the plotted range. Imported labels
  // cannot execute even if they look like an Excel formula.
  const footer=typed.length+2;
  dest.rows.push([],['Snapshot',excelLiteral(agentText(data.input.title,255))],
    ['Visible rows',String(data.rows.length)],['Matching rows',String(report.matched)],
    ['Groups shown',String(typed.length)],['All groups',String(report.groups)],
    [excelLiteral(analysisMeasure(plan)),transformRaw(report.total)]);
  if(plan.filter_field)dest.rows.push(['Filter',excelLiteral(agentText(plan.filter_field+' = '+(transformText(plan.filter_value)||'(blank)'),255))]);
  dest.widths[0]=Math.max(164,dest.widths[0]);dest.widths[1]=Math.max(170,dest.widths[1]);
  dest.styles[ref(1,footer+5)]={...style,bold:true};
  for(let y=footer;y<dest.rows.length;y++)dest.styles[ref(0,y)]={bold:true};
  add(dest);notice('Added an analysis snapshot on '+dest.name+'. Use the recipe to repeat it.');
}
function insertAnalysisPivot(data,plan,report,kind){
  const reason=analysisPivotReason(data,plan,report);
  if(reason)throw Error(reason);
  analysisEnsureCurrent(data);
  const {i,range,table}=data.input;
  const source={sheet:book.sheets[i].name,range:range.slice(),...(table?{table:table.name}:{})};
  const by=plan.by,aggregate=pivotValue(plan.field,plan.aggregate.toUpperCase());
  const format=analysisStyle(data,plan).numFmt;
  if(format)aggregate.format=format;
  const sorts=plan.order==='source'?[]:[{field:by,order:plan.order==='desc'?'descending':'ascending',
    ...(plan.order==='label'?{}:{measure:0})}];
  const layout=buildPivotLayout({name:nextPivotName(),source,rowFields:[by],colFields:[],pages:[],
    values:[aggregate],totals:false,subtotals:false,expand:false,sorts});
  const {view,styles}=layout,[x,y]=view.first;
  const conflict='The live PivotTable would differ from this answer. Insert a snapshot instead.';
  if(view.rows.length!==report.items.length)throw Error(conflict);
  const dest=sheet(uniqueName('Analysis'),layout.data);
  const plot=analysisPlot(plan,kind,plotPivotRange(view),3,view.name);
  Object.assign(dest,{widths:pivotColumnSizes(layout),styles,pivotViews:[view],freezeRows:y,plots:[plot]});
  // Verify the actual formula results and row identities before the
  // transaction reaches history, storage or the drawing layer.
  addCheckedSheet(dest,()=>{
    for(const [n,item] of report.items.entries()){
      const row=view.rows[n].items[0],label=item.label;
      const value=model.getCell(book.index,y+n+1,x+1),expected=analysisNumber(item.value);
      const sameLabel=/^[ndt]/.test(label)?row?.numeric&&+row.value===+label.slice(1)-(label[0]==='d'?excelOffset():0):
        label[0]==='b'?row?.logical&&row.value===transformText(label):!row?.numeric&&!row?.logical&&row?.value===label.slice(1);
      if(!sameLabel||value?.type!==1||!Number.isFinite(+value.text)||
          Math.abs(+value.text-expected)>1e-10*Math.max(1,Math.abs(expected)))throw Error(conflict);
    }
  },model.lastCalculation);
  notice('Inserted '+view.name+' and its chart. Refresh the PivotTable to update groups and order.');
}
