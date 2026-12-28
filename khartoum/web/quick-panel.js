"use strict";
function quickAnalysis(){
  const source=quickSelection(),[l,t,r,d]=source.range;
  const p=panel('Quick Analysis','Apply',()=>{
    if(!draft)throw Error('Choose an available preview first.');
    draft.apply();
  });
  p.dialog.classList.add('quick-panel');
  let draft,tab='Formatting';
  const selected={
    Formatting:source.numeric?'DataBar':'DuplicateValues',Charts:'column',Totals:'SUM',
    Tables:source.table?'pivot':'table',Sparklines:'line'
  };
  const choices={
    Formatting:[['DataBar','Data bars'],['ColorScale','Color scale'],['IconSet','Icons'],['AboveAverage','Above average'],['Top10','Top 10%'],['DuplicateValues','Duplicates']],
    Charts:[['column','Column'],['line','Line'],['bar','Bar'],['area','Area'],['stack','Stacked'],['pie','Pie']],
    Totals:[['SUM','Sum'],['AVERAGE','Average'],['COUNTA','Count'],['share','% of total'],['running','Running total']],
    Tables:[['table','Table'],['pivot','PivotTable']],
    Sparklines:sparkTypes
  };
  const headers=checkBox('Headers',source.header),labels=checkBox('Row labels',source.labels&&source.numeric);
  const visible=checkBox('Visible rows only',source.hidden);
  headers.el.disabled=t===d||!!source.table;
  labels.el.disabled=l===r;
  const tabs=element('div','quick-tabs'),gallery=element('div','quick-gallery');
  tabs.setAttribute('role','tablist');tabs.setAttribute('aria-label','Analysis tools');
  gallery.setAttribute('role','group');gallery.setAttribute('aria-label','Options');
  const top=group(element('b','quick-range',displayedAddress(source.range)),element('div','grow'),headers.row,labels.row);
  top.classList.add('quick-range-line');
  const horizontal=r-l>Number(labels.el.checked),vertical=d-t>Number(headers.el.checked);
  const direction=selectInput('Output',[['below','Below · by column'],['right','Right · by row']],vertical||!horizontal?'below':'right');
  const output=group(element('small','','Output'),direction,visible.row);
  output.classList.add('quick-output');
  const fields=seq(r-l+1).map(j=>[j,valueAt(l+j,t)||col(l+j)]);
  const rows=selectInput('Rows',fields,0);
  const value=fields.findLast(([j])=>j&&seq(Math.min(50,d-t)).some(k=>source.cell(l+j,t+k+1)?.type===1));
  const metric=selectInput('Values',fields,value?.[0]??r-l);
  const op=selectInput('Summarize by',[['SUM','Sum'],['COUNT','Count'],['AVERAGE','Average'],['MIN','Minimum'],['MAX','Maximum']],value?'SUM':'COUNT');
  const pivot=group(labelled('Rows',[rows]),labelled('Values',[metric]),labelled('Summarize by',[op]));
  pivot.classList.add('quick-fields');
  const preview=element('div','quick-preview'),info=element('small','quick-info');
  info.setAttribute('aria-live','polite');
  function draw(){
    const kind=selected[tab];
    p.message.textContent=info.textContent='';preview.replaceChildren();
    p.ok.disabled=true;draft=null;
    output.hidden=tab!=='Totals'&&tab!=='Sparklines';
    visible.row.hidden=tab!=='Totals';
    pivot.hidden=tab!=='Tables'||kind!=='pivot';
    labels.row.hidden=tab==='Tables';
    for(const btn of gallery.children)btn.setAttribute('aria-pressed',String(btn.dataset.key===kind));
    try{
      const data=quickBody(source,headers.el.checked,labels.el.checked);
      draft=quickDraft(preview,data,{tab,kind,below:direction.value==='below',visible:visible.el.checked,
        row:+rows.value,metric:+metric.value,op:op.value});
      p.ok.textContent=draft.confirm;p.ok.disabled=false;
      info.textContent=draft.info;
    }catch(e){
      p.ok.textContent='Apply';p.message.textContent=e.message;
      preview.replaceChildren(element('div','quick-hint','Adjust the options to preview this selection.'));
    }
  }
  function show(name){
    tab=name;
    for(const btn of tabs.children){
      const chosen=btn.title===name;
      btn.setAttribute('aria-selected',String(chosen));btn.tabIndex=chosen?0:-1;
    }
    if(tab==='Sparklines')direction.value=horizontal?'right':'below';
    if(tab==='Totals')direction.value=vertical||!horizontal?'below':'right';
    gallery.replaceChildren();
    for(const [id,label] of choices[tab]){
      const btn=action(label,()=>{selected[tab]=id;draw()});
      btn.dataset.key=id;gallery.append(btn);
    }
    draw();
  }
  for(const [name,img] of [['Formatting','Palette'],['Charts','ChartColumn'],['Totals','Sigma'],['Tables','Table2'],['Sparklines','Activity']]){
    const btn=action(name,()=>show(name),'',img);
    btn.setAttribute('role','tab');
    btn.onkeydown=e=>{
      const items=[...tabs.children],i=items.indexOf(btn);
      const step={ArrowRight:i+1,ArrowLeft:i-1,Home:0,End:items.length-1}[e.key];
      if(step==null)return;
      e.preventDefault();
      const next=items[(step+items.length)%items.length];next.click();next.focus();
    };
    tabs.append(btn);
  }
  p.content.append(top,tabs,gallery,output,pivot,preview,info);
  p.content.onchange=draw;
  show(tab);p.open(tabs.firstChild);
}
