"use strict";
// Draw with the same formatters, formula engine and chart paths as the sheet.
// The first few items and the final item provide context for long ranges.
function quickSample(n,limit){
  return n<=limit?seq(n):seq(limit-1).concat(n-1);
}
function quickGrid(host,source,entry,table){
  const {range:[l,t,r],end,header,cell}=source;
  const top=t-Number(!!table&&!header),xs=quickSample(r-l+1,5),ys=quickSample(end-top+1,7);
  const sample=element('div','quick-grid'+(table?' table-sample':''));
  sample.style.gridTemplateColumns='repeat('+xs.length+',minmax(72px,1fr))';
  const rules=entry?[...(current().rules||[]),entry]:[];
  try{
    for(const dy of ys)for(const dx of xs){
      const x=l+dx,y=top+dy,head=dy===0&&(header||table);
      const value=y>=t&&cell(x,y),num=value?.type===1?+value.text:null;
      const st=y<t?{}:entry?conditionalStyle(x,y,sheetCellStyle(current(),x,y),rules):sheetCellStyle(current(),x,y);
      const label=head&&table?table.columns[dx].name:renderedValue(valueAt(x,y),num,st);
      const field=element('div',num==null?'':'amount');
      if(!table&&head)field.classList.add('heading');
      if(table)paintTableCell(field,table,x,y,true);
      if(entry&&inRect(x,y,entry.range)){
        if(st.bg)field.style.backgroundColor=st.bg;
        if(st.bg||st.color)field.style.color=displayColor(st.color,st.bg);
        if(st.bar)field.style.backgroundImage=st.bar;
        if(st.bold)field.style.fontWeight='700';
        paintConditional(field,st);
      }
      field.append(element('span','',st.hideValue?'':label));
      if(head&&table)field.insertAdjacentHTML('beforeend',icon('ChevronDown'));
      if(y>=t)field.title=ref(x,y)+' · '+label;
      if(dx>=xs.length||dy>=ys.length)field.classList.add(dx>=xs.length?'skip-x':'skip-y');
      sample.append(field);
    }
  }finally{if(entry)model.ruleStats.delete(entry)}
  host.append(sample);
  return xs.length<r-l+1||ys.length<end-top+1?' · Sample includes last '+(ys.length<end-top+1?'row':'column'):'';
}
function quickValues(host,entries){
  const show=quickSample(entries.length,6).map(i=>entries[i]);
  const answers=model.probe(show,true);
  const list=element('div','quick-values');
  for(const [j,{x,y,formula,code}] of show.entries()){
    const cell=answers[j][0];
    const expr=editorFormula('='+formula,x,y);
    const number=cell?.type===1?+cell.text:null;
    const value=renderedValue(cell?.text||'',number,code?{numFmt:code}:sheetCellStyle(current(),x,y));
    const line=group(element('b','',displayedAddress([x,y,x,y])),element('code','',expr),element('strong','',value));
    line.title=expr+' → '+value;
    if(cell?.type===16)line.classList.add('failed');
    if(j===show.length-1&&entries.length>show.length)line.classList.add('skip-y');
    list.append(line);
  }
  host.append(list);
}
function quickDraft(host,source,options){
  const {tab,kind,below,visible,row,metric,op}=options;
  const {range,data,header,table}=source,[l,t,r,d]=range;
  const show=displayedAddress;
  if(tab==='Formatting'){
    requireUnprotected(current());
    const entry=quickRule(source,kind);
    if(kind!=='DuplicateValues'&&!ruleStats(entry).numbers.length){
      model.ruleStats.delete(entry);
      throw Error('Choose numeric cells or use Duplicates for text.');
    }
    const note=quickGrid(host,source,entry);
    return {info:show(data)+' · '+conditionTitle(entry.rule)+note,confirm:'Apply rule',
      apply:()=>change(()=>(current().rules??=[]).push(entry))};
  }
  if(tab==='Charts'){
    requireAction(current(),'objects');
    const {p,output}=quickChartDraft(source,kind);
    host.append(plotSVG(p,output,Math.max(300,Math.min(634,innerWidth-62)),238));
    const n=output.series.length,m=output.categories.length;
    return {info:n+' series · '+m+' categories'+(kind==='pie'?' · First value series':'')+' · '+show([p.x,p.y,p.x,p.y]),
      confirm:'Insert chart',apply:()=>savePlot(p)};
  }
  if(tab==='Totals'){
    const draft=quickTotals(source,kind,below,visible);
    quickValues(host,draft.entries);
    const n=draft.entries.length;
    return {info:show(draft.range)+' · '+n+' formula'+(n===1?'':'s')+(n>6?' · First five and last shown':''),
      confirm:'Insert totals',apply:()=>quickWriteTotals(draft)};
  }
  if(tab==='Sparklines'){
    requireAction(current(),'objects');
    const {g,range:dest}=quickSpark(source,kind,below);
    const gallery=element('div','quick-sparks');
    for(const index of quickSample(g.series.length,4)){
      const item=g.series[index],row=group(element('b','',item.address),sparkSVG(g,item,315,46));
      row.title=item.data;gallery.append(row);
    }
    host.append(gallery);
    const n=g.series.length;
    return {info:show(dest)+' · '+n+' sparkline'+(n===1?'':'s')+(n>4?' · First three and last shown':''),
      confirm:'Insert sparklines',apply:()=>sparkEdit(g)};
  }
  if(kind==='table'){
    requireUnprotected(current());
    if(table)throw Error('The selection is already a table. Choose PivotTable to summarize it.');
    const name=newTableName(),bottom=d+Number(!header),area=[l,t,r,bottom];
    ensureTableSpace(area);
    if(!header)ensureTableSpace([l,d+1,r,d+1],null,true);
    const columns=header?tableColumns(l,t,r):seq(r-l+1).map(j=>({name:'Column'+(j+1)}));
    const draft={name,columns,range:[l,t-Number(!header),r,d],stripes:true,style:tableStyles[0][0]};
    const note=quickGrid(host,source,null,draft);
    return {info:name+' · '+show(area)+(header?'':' · Shift data down one row')+note,
      confirm:'Create table',apply:()=>createTable(range,name,{hasHeaders:header,style:draft.style})};
  }
  const layout=quickPivot(source,row,metric,op),sample=element('div','summary-sample');
  previewPivot(layout,sample);
  host.append(sample);
  return {info:'New worksheet · '+layout.view.name+' · '+layout.groups+' source rows',
    confirm:'Create PivotTable',apply:()=>putPivot(layout)};
}
