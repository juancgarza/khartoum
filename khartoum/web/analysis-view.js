'use strict';
function analysisSeries(items){
  const values=items.map(item=>analysisNumber(item.value)),numbers=values.filter(Number.isFinite);
  // Scale before computing the span so opposite-sign values near the
  // largest worksheet number do not overflow when subtracted.
  const scale=Math.max(...numbers.map(Math.abs))||1;
  const lo=Math.min(0,...numbers)/scale,hi=Math.max(0,...numbers)/scale;
  const ratio=value=>(value/scale-lo)/(hi-lo||1);
  return {values,ratio,zero:ratio(0)};
}
function analysisTrend(items,plan,series){
  const svg=document.createElementNS('http://www.w3.org/2000/svg','svg');
  svg.setAttribute('class','ad-trend');
  svg.setAttribute('viewBox','0 0 800 106');
  svg.setAttribute('preserveAspectRatio','none');
  svg.setAttribute('aria-hidden','true');
  const x=i=>8+i*784/Math.max(items.length-1,1),y=value=>97-series.ratio(value)*88;
  const shape=(kind,attrs)=>{
    const node=document.createElementNS(svg.namespaceURI,kind);
    for(const [k,v] of Object.entries(attrs))node.setAttribute(k,v);
    svg.append(node);return node;
  };
  shape('path',{d:'M8 '+y(0)+'H792',class:'ad-axis'});
  let d='',op='M';
  for(const [n,amount] of series.values.entries()){
    if(amount==null){op='M';continue}
    d+=op+x(n)+' '+y(amount);op='L';
  }
  shape('path',{d,class:'ad-curve'});
  for(const [n,item] of items.entries()){
    const amount=series.values[n];
    if(amount==null)continue;
    const dot=shape('circle',{cx:x(n),cy:y(amount),r:3.5});
    const title=document.createElementNS(svg.namespaceURI,'title');
    title.textContent=analysisGroupText(plan,item.label)+' · '+amount;dot.append(title);
  }
  return svg;
}
function analysisPercent(fraction){
  return fraction.toLocaleString('en-US',{style:'percent',maximumFractionDigits:1});
}
function analysisAnswer(data,plan,report,kind,inspect,page){
  const section=element('div','ad-answer');
  const {items}=report,style=analysisStyle(data,plan);
  const total=analysisDisplay(report.total,style);
  const heading=element('h3','ad-answer-heading',analysisTitle(plan));
  const count=element('small','ad-census',auditNumber(report.matched)+' of '+auditNumber(data.rows.length)+' visible rows'+
    (data.input.hidden?' · '+auditNumber(data.input.hidden)+' hidden or filtered out':'')+
    (report.matched>report.used?' · '+(report.matched-report.used)+' blank values skipped':''));
  const measure=element('strong','ad-total',total);
  measure.title=report.total.slice(1);
  const left=element('div','ad-caption');left.append(heading,count);
  const headline=element('div','ad-headline');headline.append(left,measure);
  section.append(headline);
  if(!items.length){
    section.append(element('p','ad-blank','No rows matched. Check the filter value and its type.'));return section;
  }
  const series=analysisSeries(items),formatted=item=>analysisDisplay(item.value,style);
  const best=items[0],first=analysisGroupText(plan,best.label);
  if(!plan.offset&&plan.by&&report.groups>1&&best.rank===1){
    const adjective=plan.order==='asc'?'Lowest':'Highest';
    const msg=best.tied>1?best.tied+' groups tie at '+formatted(best):adjective+' · '+agentText(first,120)+' at '+formatted(best);
    const share=best.share&&best.tied===1?analysisNumber(best.share):null;
    section.append(element('p','ad-insight',msg+(share==null?'':' · '+analysisPercent(share)+' of total')));
  }
  if(report.trend){
    const direction=report.trend==='increasing'?'Increased':'Decreased';
    section.append(element('p','ad-insight',direction+' at every step across '+report.groups+' observed dates or periods.'));
  }
  const majority=items.find(item=>item.share&&analysisNumber(item.share)>0.5);
  if(majority){
    const group=agentText(analysisGroupText(plan,majority.label),100);
    section.append(element('p','ad-pattern',group+' accounts for more than half the total.'));
  }
  if(report.outliers){
    const details=element('details','ad-limit aw-more');
    details.append(element('summary','',report.outliers+(report.outliers===1?' unusual group':' unusual groups')+' across the full result'),
      element('p','ad-help','Unusual values fall more than 1.5 times the interquartile range below the first quartile ('+
        analysisDisplay(report.q1,style)+') or above the third ('+analysisDisplay(report.q3,style)+'). '+
        'Blood uses QUARTILE.INC across all group values, with at least eight numeric groups.'));
    section.append(details);
  }
  if(kind==='line'&&items.length>1)section.append(analysisTrend(items,plan,series));
  const list=element('div','ad-bars');
  list.setAttribute('role','group');list.setAttribute('aria-label','Groups and underlying records');
  for(const [i,item] of items.entries()){
    const label=analysisGroupText(plan,item.label),amount=series.values[i];
    const bar=action('',()=>inspect(item),'ad-bar');
    bar.setAttribute('aria-label','Show rows for '+agentText(label,140)+' · '+formatted(item));
    const name=element('span','ad-name',agentText(label,140));name.title=label;
    const track=element('span','ad-track'),fill=element('span',amount<0?'ad-fill ad-loss':'ad-fill');
    track.setAttribute('aria-hidden','true');
    const point=series.ratio(amount||0);
    track.style.setProperty('--zero',series.zero*100+'%');
    fill.style.left=Math.min(series.zero,point)*100+'%';fill.style.width=Math.abs(point-series.zero)*100+'%';
    track.append(fill);
    const metric=element('strong','ad-metric',formatted(item));metric.title=item.value.slice(1);
    const rows=element('small','ad-members',auditNumber(item.members.length)+(item.members.length===1?' row':' rows'));
    const id=element('span','ad-label');id.append(name);
    if(item.outlier){
      const flag=item.outlier==='high'?'Unusually high':'Unusually low';
      id.append(element('small','ad-flag',flag));
      bar.setAttribute('aria-label',bar.getAttribute('aria-label')+' · '+flag);
    }
    bar.append(id,track,metric,rows);list.append(bar);
  }
  section.append(list);
  const summary=element('small','ad-more','Select a group to see its source rows.');
  const pager=element('div','ad-pager');pager.append(summary);
  if(report.groups>items.length){
    const end=plan.offset+items.length;
    summary.textContent='Groups '+(plan.offset+1)+'–'+end+' of '+report.groups;
    const prev=action('Previous',()=>page(Math.max(0,plan.offset-plan.limit)),'outline');
    const next=action('Next',()=>page(end),'outline');
    prev.disabled=!plan.offset;next.disabled=end>=report.groups;
    pager.append(prev,next);
  }
  section.append(pager);return section;
}
function analysisRecords(data,plan,group,leave,jump,offset=0){
  const {input,frame,rows}=data;
  const panel=element('div','ad-records'),back=action('Back to answer',leave,'outline','ArrowLeft');
  const label=analysisGroupText(plan,group.label);
  const heading=element('h3','',agentText(label,120)+' · '+auditNumber(group.members.length)+' source rows');
  panel.append(groupRow(back,heading));
  const firstCell=input.xs[Math.max(0,frame.columns.indexOf(plan.field||plan.by))];
  const count=20,values=group.members.slice(offset,offset+count).map(member=>{
    const at=member-1,y=rows[at],start=at*frame.columns.length;
    const cell=action(ref(firstCell,y),()=>jump(firstCell,y),'aw-ref');
    return [cell,...input.xs.map((_,i)=>agentText(transformText(frame.cells[start+i]),160))];
  });
  panel.append(agentResultTable('Source records',['Go to',...frame.columns],values));
  if(group.members.length>count){
    const nav=element('div','ad-pager');
    const page=start=>{
      const next=analysisRecords(data,plan,group,leave,jump,start);
      panel.replaceWith(next);next.querySelector('button').focus();
    };
    const prev=action('Previous rows',()=>page(offset-count),'outline'),next=action('Next rows',()=>page(offset+count),'outline');
    prev.disabled=offset===0;next.disabled=offset+count>=group.members.length;
    nav.append(element('small','ad-more','Rows '+(offset+1)+'–'+(offset+values.length)),prev,next);panel.append(nav);
  }
  return panel;
  function groupRow(...nodes){const top=element('div','ad-records-head');top.append(...nodes);return top}
}
