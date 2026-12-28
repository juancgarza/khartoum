'use strict';
function profileBar(p){
  const bar=element('span','cp-bar');
  bar.setAttribute('aria-hidden','true');
  const n=p.valid+p.errors+p.empty;
  for(const kind of ['valid','errors','empty'])if(p[kind]){
    const part=element('span','cp-'+kind);part.style.flexGrow=p[kind]/n;bar.append(part);
  }
  return bar;
}
function profileDisplay(raw){
  if(!raw)return '—';
  if(raw[0]!=='n')return transformText(raw);
  const n=+raw.slice(1);
  return Math.abs(n)>1e12||n&&Math.abs(n)<1e-6?raw.slice(1):n.toLocaleString('en-US',{maximumSignificantDigits:10});
}
function profileQuality(p,count){
  const list=element('dl','cp-quality');
  for(const [key,label] of [['valid','Valid'],['errors','Error'],['empty','Empty'],['distinct','Distinct'],['unique','Unique']]){
    const part=element('div','cp-'+key),title=element('dt','',label);
    const value=element('dd','',auditNumber(p[key]));
    if(key==='distinct'||key==='unique'){
      part.title=key==='distinct'?'Different populated values':'Values seen exactly once';
    }else{
      const pct=count?Intl.NumberFormat('en-US',{style:'percent',maximumFractionDigits:1}).format(p[key]/count):'—';
      value.append(element('small','',pct));
    }
    part.append(title,value);list.append(part);
  }
  return list;
}
function profileStats(p){
  const stats=element('dl','cp-stats');
  function pair(label,text){
    const item=element('div'),number=element('dd','',text);
    number.title=text;item.append(element('dt','',label),number);stats.append(item);
  }
  if(profileType(p)==='Mixed'){
    for(const [key,title] of [['numbers','Numbers'],['texts','Text'],['dates','Dates'],['times','Times'],['booleans','Logical']])
      if(p[key])pair(title,auditNumber(p[key]));
  }
  if(p.minimum){
    pair('Minimum',profileDisplay(p.minimum));pair('Maximum',profileDisplay(p.maximum));
  }
  if(p.numbers){
    pair('Sum',profileDisplay(p.total));pair('Average',profileDisplay(p.average));
    pair('Sample std. dev.',profileDisplay(p.deviation));
  }
  if(p.texts){pair('Shortest text',auditNumber(p.shortest));pair('Longest text',auditNumber(p.longest))}
  if(p.empty_text)pair('Empty strings',auditNumber(p.empty_text));
  return stats;
}
function profileDistribution(frame,j,p,visit){
  const count=frame.columns.length,chart=element('div','cp-distribution');
  const head=group(element('h4','','Value distribution'),element('div','grow'),
    element('small','',p.distinct>p.common.length?'Top '+p.common.length+' of '+auditNumber(p.distinct):'Occurrences'));
  chart.append(head);
  if(!p.common.length)chart.append(element('small','','No populated values in this column.'));
  for(const {row,count:n} of p.common){
    const value=profileDisplay(frame.cells[(row-1)*count+j]);
    const item=action('',()=>visit(row),'cp-freq'),track=element('span','cp-track'),bar=element('span');
    const label=element('span','cp-value',value);
    bar.style.width=100*n/p.common[0].count+'%';
    track.append(bar);
    item.title='Show first occurrence of '+value;
    item.setAttribute('aria-label',value+', '+auditNumber(n)+(n===1?' occurrence':' occurrences')+'. Show first.');
    item.append(label,track,element('span','cp-times',auditNumber(n)));chart.append(item);
  }
  return chart;
}

function columnProfilePanel(input,known){
  let source=input||profileRangeSelection();
  const ui=panel('Column profile',null),{dialog,form,content,message,footer}=ui;
  dialog.classList.add('column-profile');
  const query=source.i===null,header=checkBox('First row has headings',!!source.header);
  const match=checkBox('Match case',true);
  const size=selectInput('Rows to profile',[['sample','First 1,000 rows'],['full',query?'All rows':'All visible rows']],
    !query&&source.available>1000?'sample':'full');
  const title=element('strong','cp-title'),meta=element('small','cp-meta');
  meta.setAttribute('role','status');
  const top=element('div','cp-head'),sourceName=element('div','cp-source');
  const tools=element('div','cp-tools');
  sourceName.append(title,meta);tools.append(size,header.row,match.row);top.append(sourceName,tools);
  const main=element('div','cp-body'),list=element('div','cp-list'),view=element('div','cp-view');
  list.setAttribute('role','group');list.setAttribute('aria-label','Profiled columns');
  const pick=selectInput('Profile column',[]);
  pick.className='cp-choose';pick.onchange=()=>show(+pick.value);
  main.append(list,pick,view);content.append(top,main);
  const report=action('Add report sheet',()=>{
    try{
      const options={scope:scopeLabel(),matchCase:match.el.checked};
      addQuerySheet(profileSummaryTable(source.title,batch.frame,counts,options),null,'Column profile');
      dialog.close();
    }catch(e){message.textContent=e.message}
  },'outline','Sheet');
  const close=action('Done',()=>dialog.close(),'primary');
  const note=element('small','cp-note','Distinct counts different values. Unique counts values that occur once. Both skip errors and blanks.');
  footer.replaceChildren(note,element('div','grow'),report,close);
  report.hidden=query;
  form.onsubmit=e=>{e.preventDefault()};
  let selected=source.selected,counts,batch,active;
  function visit(n){
    try{
      if(query){dialog.close();source.onRow(n-1,selected)}
      else{
        const id=auditId(source.i,source.xs[selected],batch.rows[n-1]);
        jumpAuditCell(id);dialog.close();
      }
    }catch(e){message.textContent=e.message}
  }
  function show(j){
    if(!counts?.[j])return;
    selected=j;pick.value=String(j);
    for(const [index,item] of [...list.children].entries())item.setAttribute('aria-pressed',String(index===j));
    const p=counts[j],frame=batch.frame;
    const head=group(element('h3','',frame.columns[j]),element('div','grow'),element('span','cp-type',profileType(p)));
    const jumps=element('div','cp-jumps');
    for(const [n,text] of [[p.first_error,'First error'],[p.first_empty,'First empty'],[p.first_repeat,'First repeat']]){
      if(!n)continue;
      const address=query?'row '+n:ref(source.xs[j],batch.rows[n-1]);
      jumps.append(action(text+' · '+address,()=>visit(n),'outline'));
    }
    view.replaceChildren(head,profileBar(p),profileQuality(p,p.valid+p.empty+p.errors),jumps,profileStats(p));
    if(p.numbers&&p.numbers<p.valid)view.append(element('small','','Numeric statistics use the '+auditNumber(p.numbers)+' numbers only.'));
    view.append(profileDistribution(frame,j,p,visit));
    view.scrollTop=0;
  }
  function scopeLabel(){
    const n=transformShape(batch.frame).rows;
    const text=auditNumber(n)+(n===1?' row':' rows');
    const sample=n<source.available?' of '+auditNumber(source.available):'';
    const plural=n=>n===1?'':'s';
    const hidden=(source.hidden?' · '+auditNumber(source.hidden)+' hidden row'+plural(source.hidden):'')+
      (source.hiddenCols?' · '+source.hiddenCols+' hidden column'+plural(source.hiddenCols):'');
    return text+sample+(query?'':' visible')+' · '+source.columns.length+(source.columns.length===1?' column':' columns')+hidden;
  }
  async function refresh(){
    active?.abort();
    const job=active=new AbortController();
    counts=null;batch=null;report.disabled=pick.disabled=true;message.textContent='';
    list.replaceChildren();view.replaceChildren();pick.replaceChildren();
    try{
      if(!query)source=profileRangeSelection(header.el.checked);
      title.title=title.textContent=source.title;
      header.row.hidden=!source.toggleHeader;
      const sampleRows=Math.min(1000,source.capacity);
      size.options[0].text='First '+auditNumber(sampleRows)+' rows';
      size.hidden=source.available<=sampleRows;
      size.options[1].disabled=source.available>source.capacity;
      if(size.hidden)size.value='full';
      if(size.options[1].disabled)size.value='sample';
      const sampled=size.value==='sample',limit=sampled?sampleRows:source.capacity;
      const n=Math.min(limit,source.available);
      meta.textContent='Profiling '+auditNumber(n)+' rows…';
      main.setAttribute('aria-busy','true');
      batch=source.read(n);
      const snapshot=batch.frame,fold=!match.el.checked;
      const values=known&&!sampled&&!fold?known:snapshot.cells.length>16000?
        await transformInWorker({frame:snapshot,ignore_case:fold},job.signal,0,'profile'):profileColumns(snapshot,fold);
      if(job!==active||!dialog.open)return;
      counts=values;
      meta.textContent=scopeLabel();
      for(const [j,name] of snapshot.columns.entries()){
        const p=counts[j];
        const item=action('',()=>show(j),'cp-item'),heading=element('span','cp-name',name);
        const summary=[p.valid+' valid',p.errors+' errors',p.empty+' empty'].join(', ');
        item.setAttribute('aria-label',name+', '+summary);
        item.title=name+' · '+summary;
        item.append(heading,element('small','',profileType(p)),profileBar(p));
        list.append(item);pick.add(new Option(name,j));
      }
      report.disabled=pick.disabled=false;
      show(Math.min(selected,counts.length-1));
      const btn=list.children[selected];
      if(btn)list.scrollTop=Math.max(0,btn.offsetTop-list.offsetTop-5);
    }catch(e){if(job===active){message.textContent=e.message;meta.textContent='Profile unavailable.'}}
    finally{if(job===active)main.setAttribute('aria-busy','false')}
  }
  size.onchange=match.el.onchange=header.el.onchange=refresh;
  dialog.addEventListener('close',()=>{active?.abort();active=null},{once:true});
  ui.open(close);refresh();
}
