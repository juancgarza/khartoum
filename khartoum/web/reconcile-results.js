'use strict';
function showReconciliationStep(data,describe,table,jump){
  describe(data.left.source+' ↔ '+data.right.source+' · '+auditNumber(data.passed)+' of '+auditNumber(data.checked)+
    ' groups matched · '+auditNumber(data.repeated)+' repeated · '+auditNumber(data.omittedRows)+' rows omitted.');
  const findings=Object.entries(data.statusCounts).filter(([k,n])=>n&&k!=='matched');
  if(findings.length)describe(findings.map(([k,n])=>reconciliationStatuses[k]+' '+auditNumber(n)).join(' · '));
  if(data.items.length){
    const show=data.items[0].delta!==undefined;
    table(['Group','Status','Left','Right',...(show?['Difference']:[])],data.items.map(g=>[
      g.group,reconciliationStatuses[g.status],g.left?jump(g.left.address):'—',g.right?jump(g.right.address):'—',
      ...(show?[g.delta??'—']:[])
    ]));
    if(data.next!=null)describe('More groups start at offset '+data.next+'.');
  }
  if(data.members){
    table(['Side','Key','Amount'],data.members.items.map(r=>[r.side,jump(r.key),r.amount?jump(r.amount):'—']));
    if(data.members.next!=null)describe('More source rows start at offset '+data.members.next+'.');
  }
}
function reconciliationKey(data,g,side,n){
  const source=data[side],w=source.plan.frame.columns.length;
  const row=n||g[side][0];
  if(!row)return '';
  const parts=[];
  for(let j=0;j<source.info.keys.length;j++){
    const raw=source.plan.frame.cells[(row-1)*w+j];
    const label=reconciliationSourceValue(raw);
    parts.push(label===''?'(blank)':raw.startsWith('s')?JSON.stringify(label):String(label));
  }
  return parts.join(' · ');
}
function reconcilePanelResults(context,data,step,currentBook,edit){
  const {view,session,draft,run,dialog,mode,note,subtitle,jump,bottom,message}=context;
  const {summary:s}=data;
  const money=!!s.left.amount,per=10;
  const filter=selectInput('Filter groups',Object.entries(reconciliationFilters).map(([key,label])=>{
    const count=key==='all'?s.checked:key==='exceptions'?s.failed:s.statusCounts[key];
    return [key,label+' ('+auditNumber(count)+')'];
  }),s.failed?'exceptions':'all');
  const search=textInput('Search key values','','search');
  search.placeholder='Find a key';search.onkeydown=e=>{if(e.key==='Enter')e.preventDefault()};
  const shared=checkBox('Include key values and amounts in exports');
  const metrics=element('div','aw-counts rc-metrics');
  for(const [n,title] of [[s.passed,'Matched'],[s.failed,'To review'],[s.repeated,'Repeated keys'],[s.rows,'Source rows']]){
    const item=element('div');item.append(element('b','',auditNumber(n)),element('span','',title));
    if(n&&title==='To review')item.className='rc-bad';
    metrics.append(item);
  }
  const heading=subtitle(s.left.source+' ↔ '+s.right.source);
  const summary=note(auditNumber(s.checked)+' groups · '+reconciliationModes[s.duplicates]+' · '+
    reconciliationTextModes[s.text]+(money?' · '+(s.decimals==null?'Unrounded':s.decimals+' decimal places')+
      ' · Tolerance '+s.tolerance:' · Keys only')+(s.visibleOnly?' · '+auditNumber(s.omittedRows)+' rows omitted':''));
  const result=element('div','rc-list'),controls=element('div','rc-filters');
  controls.append(filter,search);
  const tools=element('div','aw-actions rc-exports');
  const excel=run('Excel report',()=>{
    currentBook();
    const bytes=reconciliationReportBytes(data,shared.el.checked);
    download('Reconciliation.xlsx',bytes,officeMime(false));
  },'outline','FileDown');
  const insert=run('Add report sheet',()=>{
    currentBook();
    insertReconciliation(data,shared.el.checked);dialog.close();
  },'outline','Sheet');
  tools.append(shared.row,element('div','grow'),insert,excel);
  const add=run('Add to recipe',()=>{
    currentBook();
    draft.steps=agentDraftSteps(session,{format:session.recipes.format,steps:[...(draft.steps||[]),step]});
    draft.result=null;mode('recipes');
  },'primary','ListRestart');
  const back=action('Edit comparison',edit,'outline','ArrowLeft');
  let offset=0,indices=[],searchKeys=null;
  function format(number){
    if(number==null)return '—';
    if(s.decimals==null||Math.abs(number)>=1e15)return String(number);
    return number.toLocaleString('en-US',{minimumFractionDigits:s.decimals,maximumFractionDigits:s.decimals});
  }
  function pager(from,total,fn,unit){
    const last=Math.min(total,from+per);
    const span=last===from+1?auditNumber(last):auditNumber(from+1)+'–'+auditNumber(last);
    const status=element('small','aw-hint',unit+' '+span+' of '+auditNumber(total));
    status.setAttribute('role','status');
    const previous=action('Previous',()=>fn(from-per),'outline','ArrowLeft');
    const next=action('Next',()=>fn(last),'outline','ArrowRight');
    previous.disabled=!from;next.disabled=last>=total;
    const bar=group(status,element('div','grow'),previous,next);
    bar.classList.add('aw-page');
    if(total<=per)previous.hidden=next.hidden=true;
    return bar;
  }
  function statusCell(key){
    return element('span',key==='matched'?'aw-current':'aw-error',reconciliationStatuses[key]);
  }
  function summaryCell(item,side){
    const value=item[side];if(!value)return '—';
    const cell=element('div','rc-cell');
    if(money)cell.append(element('b','',format(value.total)));
    cell.append(jump(value.address));
    if(value.rows>1)cell.append(element('small','aw-hint',auditNumber(value.rows)+' rows'));
    return cell;
  }
  function narrowTable(table){
    table.classList.add('rc-narrow');
    const labels=Array.from(table.querySelectorAll('th'),cell=>cell.textContent);
    for(const row of table.querySelectorAll('tbody tr')){
      for(const [i,cell] of Array.from(row.cells).entries())cell.dataset.title=labels[i];
    }
  }
  function list(from){
    offset=from;
    result.replaceChildren();
    if(!indices.length){
      const empty=note('No groups match this filter.');empty.setAttribute('role','status');result.append(empty);return;
    }
    const rows=indices.slice(offset,offset+per).map(i=>{
      const g=data.groups[i],item=reconciliationItem(data,i,true);
      const key=reconciliationKey(data,g,g.left.length?'left':'right');
      const btn=action('Group '+(i+1),()=>inspect(i,0),'aw-ref');
      const title=element('span','rc-key',agentText(key,90));
      const group=element('div','rc-cell');group.append(btn,title);
      return [group,statusCell(g.status),summaryCell(item,'left'),summaryCell(item,'right'),
        ...(money?[element('span',g.status==='difference'?'aw-error':'',format(item.delta))]:[])];
    });
    const table=agentResultTable('Reconciliation groups',['Key','Status','Left','Right',...(money?['Left − right']:[])],rows);
    table.classList.add('rc-table');narrowTable(table);
    result.append(pager(offset,indices.length,next=>{
      list(next);result.querySelector('.aw-page').scrollIntoView({block:'nearest'});
      result.querySelector('button:not(:disabled)')?.focus({preventScroll:true});
    },'Groups'),table);
  }
  function filtered(){
    const needle=search.value.trim().toUpperCase();
    indices=reconciliationIndices(data,filter.value);
    if(needle){
      searchKeys??=data.groups.map(g=>[...g.left.map(n=>reconciliationKey(data,g,'left',n)),
        ...g.right.map(n=>reconciliationKey(data,g,'right',n))].join('\n').toUpperCase());
      indices=indices.filter(i=>searchKeys[i].includes(needle));
    }
    list(0);
  }
  filter.onchange=search.oninput=filtered;
  function inspect(i,from){
    const g=data.groups[i],item=reconciliationItem(data,i,true),rows=[],count=g.left.length+g.right.length;
    const title=subtitle('Group '+(i+1)+' · '+reconciliationStatuses[g.status]);
    const countRows=n=>auditNumber(n)+(n===1?' row':' rows');
    const label=note([s.left.source+' · '+countRows(g.left.length),s.right.source+' · '+countRows(g.right.length),
      ...(money?['Left minus right · '+format(item.delta)]:[])].join('    /    '));
    const reasons={
      invalid_key:'A key is blank or an error. This row stays separate.',
      invalid_amount:'A value is missing, nonnumeric or too large. An incomplete total is left blank.',
      duplicate:'This key occurs more than once. Check each row before grouping split payments.',
      difference:'The totals differ by more than the selected tolerance.',
      left_only:'This key has no row on the right.',right_only:'This key has no row on the left.',
      matched:'This key meets the selected rules.'
    };
    for(let j=from;j<Math.min(from+per,count);j++){
      const side=j<g.left.length?'left':'right',src=data[side],n=g[side][j-(side==='left'?0:g.left.length)];
      const y=src.rows[n-1],value=reconciliationKey(data,g,side,n);
      const keys=element('div','aw-compare-links');
      for(const x of src.keyColumns)keys.append(jump(agentAddress(src.i,x,y)));
      const amount=element('div','rc-cell');
      if(money){
        const raw=src.plan.frame.cells[n*src.plan.frame.columns.length-1];
        const text=agentText(String(reconciliationSourceValue(raw)),120)||'(blank)';
        amount.append(element('span',reconciliationBadAmount(g,side,n)?'aw-error':'',text),jump(agentAddress(src.i,src.amountColumn,y)));
      }
      rows.push([side==='left'?'Left':'Right',element('span','rc-key',agentText(value,384)),keys,...(money?[amount]:[])]);
    }
    const members=agentResultTable('Source rows for group '+(i+1),['Side','Key','Source cells',...(money?['Amount']:[])],rows);
    narrowTable(members);
    const close=action('Back to groups',()=>show(i),'outline','ArrowLeft');
    view.replaceChildren(title,label,note(reasons[g.status]),pager(from,count,n=>inspect(i,n),'Rows'),members);
    view.scrollTop=0;
    bottom('Select a source address to inspect it on the worksheet.',close);
    close.focus();
  }
  function show(restore){
    message.textContent='';
    view.replaceChildren(heading,metrics,summary,controls,result,tools);
    view.scrollTop=0;
    bottom('Exports cover every group and include source names and cell addresses. The worksheet copy is a snapshot.',back,add);
    if(restore==null){filtered();filter.focus({preventScroll:true})}
    else result.querySelector('button[aria-label="Group '+(restore+1)+'"]')?.focus();
  }
  show();
}
