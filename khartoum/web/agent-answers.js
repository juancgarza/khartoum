'use strict';
// Keep the answer tied to the returned values. The question and any
// optional paraphrase supply no claims about the worksheet.
function agentQuestionAnswer({entry,host,jump,note,run,analyze,preview}){
  const {tool,args,result:r}=entry;
  const top=element('div','aq-answer');
  const headline=element('h3','aq-lead'),detail=element('p','aq-context');
  const lead=(title,subtitle='')=>{headline.textContent=title;detail.textContent=subtitle};
  const line=element('div','aq-evidence');
  const changed=v=>agentDisplay(v.before)+' → '+agentDisplay(v.after);
  const record=()=>agentRecordLabel(args)+' · Row '+(r.row||r.record?.row);
  if(tool==='summarize'){
    const format=value=>{
      if(value==null)return '—';
      const plain=Number(value.toPrecision(12)).toLocaleString('en-US',{maximumSignificantDigits:12});
      if(!args.field||!r.items.length)return plain;
      const {i,x,y}=agentScope().point(r.items[0].first),style=sheetCellStyle(book.sheets[i],x,y);
      if(!style.numFmt&&(!style.format||style.format==='general'))return plain;
      return renderedValue(plain,value,analysisMaskStyle(decimalFormat(style),args.aggregate))||plain;
    };
    const first=r.items[0],ranked=r.by&&['asc','desc'].includes(r.order);
    const label=r.order==='asc'?'Lowest':'Highest';
    const title=first?.value!=null&&ranked?
      (first.tied>1?first.tied+' groups tied for '+label.toLowerCase():label+' · '+first.label)+' · '+format(first.value):
      r.measure+' · '+format(r.total);
    const filter=args.where?' · '+args.where.field+' = '+JSON.stringify(args.where.equals):'';
    lead(title,[r.source,r.by?r.measure+' by '+r.by:r.measure,
      r.used+' of '+r.visibleRows+' visible rows',...(r.by?[r.measure+' overall '+format(r.total)]:[])].join(' · ')+filter);
    if(r.by&&r.items.length){
      const list=element('div','aq-chart');
      list.setAttribute('role','list');list.setAttribute('aria-label',r.measure+' by '+r.by);
      const {zero,ratio}=analysisSeries(r.items.map(item=>({value:item.value==null?'':'n'+item.value})));
      for(const item of r.items){
        const row=element('div','aq-chart-row'),rail=element('span','aq-rail'),bar=element('i');
        row.setAttribute('role','listitem');rail.setAttribute('aria-hidden','true');
        const v=item.value||0;
        bar.style.left=Math.min(zero,ratio(v))*100+'%';bar.style.width=Math.abs(ratio(v)-zero)*100+'%';
        if(v<0)bar.className='negative';
        rail.append(bar);
        const amount=element('b','',format(item.value));amount.title=String(item.value??'');
        const name=element('span','aq-label',item.label);name.title=item.label;
        const source=jump(item.first);source.title=item.rows+' source row'+(item.rows===1?'':'s')+' · Go to first';
        row.append(name,rail,amount,source);list.append(row);
      }
      line.append(list);
      if(r.items.length<r.groups)line.append(note('Showing '+r.items.length+' of '+r.groups+' groups.'));
      if(r.trend)line.append(note('Strictly '+r.trend+' across '+r.groups+' groups.'));
    }
    line.append(run('Open in Analyze data',analyze,'outline','ChartColumn'));
  }else if(tool==='read_record'||tool==='read_range'){
    const cells=r.cells;
    lead(cells.length===1?(cells[0].field||cells[0].address)+' · '+agentDisplay(cells[0]):
      (tool==='read_record'?'One matching record':cells.length+' cells'),tool==='read_record'?'':args.range);
  }else if(agentExplanations.includes(tool)){
    const last=r.items.at(-1);
    const explanation=r.next==null&&last?.description?last.description:'';
    lead((r.field||r.address)+' · '+agentDisplay(r.result),
      [r.record?record():r.address,explanation].filter(Boolean).join(' · '));
  }else if(tool==='preview_column'){
    lead(args.name+' · '+r.rows+' rows',r.table+' · '+r.destination+' · Preview only');
    line.append(element('code','aw-column-formula',r.formula),columnPreviewTable(args,r.preview));
  }else if(['goal_seek','preview_inputs','preview_record'].includes(tool)){
    const out=r.outputs[0];
    const input=r.inputs[0],label=args.output||args.watch?.[0]||out.address;
    lead(label+' · '+changed(out),[...(r.record?[record()]:[]),
      (args.input||input.address)+' '+input.from+' → '+input.to,
      r.proposal?'Preview only':'Unchanged'].join(' · '));
    line.append(agentResultTable('What-if results',['Cell','Current','Proposed'],[
      ...r.inputs.map(item=>[jump(item.address),String(item.from),String(item.to)]),
      ...r.outputs.filter(item=>!r.inputs.some(c=>item.address===c.address)).map(item=>
        [jump(item.address),agentCellLabel(item.before),agentCellLabel(item.after)])]));
    for(const warning of r.notes.slice(1))line.append(note(warning));
  }else if(tool==='check_rounding'){
    lead(roundingHeadline(r),roundingExplanation(r));
  }else if(tool==='inspect_spill'){
    lead(spillHeadline(r),r.space?'Empty space at '+r.space+'. Check it in Audit → Inspect spill.':r.note);
  }else if(tool==='investigate'){
    lead(investigationHeadline(r),r.steps+' steps · '+args.sheet+' · '+investigationStatus(r));
  }else if(tool==='trace_issues'){
    lead(r.target?r.total+' starting points for '+r.target.address:
      r.issues+(r.basis==='saved'?' Excel differences':' errors')+' in '+r.groups+' groups',args.sheet);
  }else if(agentCheckStep(tool,r)){
    lead((r.checked-r.failed)+' of '+r.checked+' checks passed',
      r.status==='missing'?'No matching record':r.status==='ambiguous'?r.matches+' matching records':
      r.keyFields?'':(r.source||r.sheet||agentStepNames[tool]));
  }else if(tool==='error_cells'||tool==='find_cells'){
    const noun=tool==='error_cells'?'visible errors':'matches';
    lead(r.total+' '+noun,args.sheet);
  }else if(tool==='trace')lead(r.items.length+' visible formula links',r.start.address+' · '+agentDisplay(r.start));
  else lead(agentStepNames[tool],args.table||args.range||args.sheet||'');
  top.append(headline);if(detail.textContent)top.append(detail);host.append(top,line);
  if(entry.observation&&tool!=='summarize'){
    const expand=agentExplanations.includes(tool)||tool==='check_rounding';
    const target=expand?element('details','aw-more'):line;
    if(expand){
      target.append(element('summary','',tool==='check_rounding'?'See the totals and contributing cells':'See formula and calculation steps'));
      host.append(target);
    }
    agentObservation({section:target,tool,data:r,index:0,args,note,jump,preview});
  }
  if(r.newErrors)host.append(element('p','aw-error',r.newErrors+' new errors in the preview. Check the affected cells before applying.'));
  const evidence=element('details','aw-more aq-command');
  evidence.append(element('summary','','Command and full result · /'+tool),
    element('pre','aw-file-code',agentCommandJSON({tool,args,result:r})));
  host.append(evidence);
}
