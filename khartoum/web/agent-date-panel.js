'use strict';
function agentDateTitle(row){
  return row.dateOrder+' · '+row.calendar.toUpperCase();
}
function agentDateFinding(data){
  const {reason,suggestion,tiedAtBest}=data.dateReview;
  if(suggestion){
    const language=calendarChoices.find(([key])=>key===suggestion.calendar)[1];
    const title=(suggestion.dateOrder==='DMY'?'Day first':'Month first')+' · '+language;
    return title+' would match '+auditNumber(suggestion.matched)+' of '+auditNumber(suggestion.checked)+' visible results. '+
      auditNumber(suggestion.improved)+' newly matching, none lost.'+
      (tiedAtBest>1?' Of the '+tiedAtBest+' tied settings, this changes the fewest fields.':'');
  }
  return ({
    empty:'No visible formulas have comparable saved results.',
    pending:'Recalculate pending formulas with F9 before comparing dates.',
    visibility:'The visible results changed between trials. Check filters before comparing dates.',
    unstable:'Recalculating with unchanged settings moved results. Check volatile formulas and circular calculations.',
    no_gain:'No date setting matched more visible results.',
    regression:'The largest improvement would also lose existing matches. Check both groups of cells before changing the workbook.',
    tie:'Several settings are tied. Check the source dates and month names before choosing.'
  })[reason];
}
async function agentDatePanel({ticket,signal,dialog,view,mode,note,subtitle,jump,bottom,active,message}){
  const status=note('Comparing date settings in memory…');
  status.setAttribute('role','status');view.append(subtitle('Date settings'),status);
  const back=action('Back to workbook check',()=>mode('inspect'),'outline','ArrowLeft');
  bottom('Calculating copies of the workbook.',back);
  await new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)));
  try{
    const data=await workerToolRead('check_excel',{suggestDates:true},{},ticket,signal,()=>agentRequire(active(),'Comparison stopped.'),({done,total})=>{
      status.textContent='Compared '+done+' of '+total+' combinations…';
    });
    if(!data||!active())return;
    const {suggestion,alternatives,bestGains,bestLosses}=data.dateReview;
    status.textContent=agentDateFinding(data);
    const top=alternatives[0],evidence=element('div','aw-date-evidence');
    const sample=(items,verb,amount)=>{
      if(!items.length)return;
      const row=element('div','aw-actions');
      row.append(element('span','',verb+' · '+auditNumber(amount)));
      for(const item of items.slice(0,5))row.append(jump(item.address));
      if(items.length<amount||amount>5)row.append(element('small','aw-hint','First '+Math.min(items.length,5)+' shown'));
      evidence.append(row);
    };
    if(['suggested','tie','regression'].includes(data.dateReview.reason)){
      if(!suggestion)evidence.append(note('Example · '+agentDateTitle(top)));
      sample(bestLosses,'Would stop matching',top.regressed);
      sample(bestGains,'Would start matching',top.improved);
      view.append(evidence);
    }
    const rows=[[agentDateTitle(data)+' (current)',data.matched,'—','—',data.checked]];
    for(const row of alternatives)rows.push([agentDateTitle(row),row.matched,row.improved,row.regressed,row.checked]);
    view.append(agentResultTable('Saved Excel values',['Order · Language','Matched','Improved','Regressed','Checked'],rows));
    const review=action(suggestion?'Review suggestion…':'Date & region…',()=>{
      dialog.close();dateOrderPanel(true,suggestion);
    },suggestion?'primary':'outline','FileClock');
    bottom('Check how the original dates were written. Saved results can be stale. Changes require confirmation.',back,review);
  }catch(e){if(active())message.textContent=e.message}
}
