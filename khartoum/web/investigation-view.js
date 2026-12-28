'use strict';
const investigationTitles={
  errors:'Find visible errors',error_path:'Follow errors to a result',spill:'Inspect the spill area',
  links:'Check direct workbook links',excel:'Compare saved Excel results',differences:'Group saved differences',
  saved_path:'Follow a changed result',dates:'Test date settings'
};
function investigationRead(r,action){
  return r.trail.find(s=>s.action===action)?.result;
}
function investigationProgress(state){
  if(typeof state==='string')return state;
  if(state.action)return 'Step '+state.step+' of up to '+state.budget+' · '+investigationTitles[state.action]+'…';
  return 'Compared '+state.done+' of '+state.total+' settings…';
}
function investigationStatus(r){
  if(r.status==='budget')return 'At step limit';
  if(r.status==='limited')return 'Partial coverage';
  return 'Investigation complete';
}
function investigationHeadline(r){
  const data=action=>investigationRead(r,action);
  if(r.lead==='input'||r.lead==='saved_input'){
    const {address,starts,reads}=data(r.lead==='input'?'errors':'differences').inputs[0];
    return address+' feeds '+(reads?issueCount(reads,'affected formula'):issueCount(starts,'starting formula'));
  }
  if(r.lead==='spill'){
    const {origin,total,state}=data('spill');
    return origin+(total?' has '+issueCount(total,'obstruction'):state==='edge'?' runs past the sheet edge':' exceeds the spill limit');
  }
  if(r.lead==='dates')return issueCount(data('dates').suggestion.improved,'result')+' would match with different date settings';
  if(r.lead==='links')return issueCount(data('links').total,'formula')+' with external references';
  if(r.lead==='loop')return 'A dependency loop needs review';
  if(r.lead==='errors')return issueCount(data('errors').issues,'error')+' in '+issueCount(data('errors').groups,'group');
  if(r.lead==='saved'){
    const {matched,checked}=data('excel');
    return issueCount(checked-matched,'difference')+' from saved Excel results';
  }
  return r.status==='complete'?'No issues found in these checks':'Some checks are still open';
}
function investigationLine(step){
  const {action,status,result:r}=step;
  if(status==='permission')return 'Skipped · '+step.tool+' was outside the grant';
  if(status!=='read')return 'Unavailable · check scope, size and visibility';
  if(action==='errors'||action==='differences'){
    const total=issueCount(r.issues,action==='errors'?'error':'difference');
    return total+' across '+issueCount(r.checked,'cell')+(r.issues?' · '+issueCount(r.groups,'group')+' · '+
      issueCount(r.starts,'start')+(r.cycles?' · '+issueCount(r.cycles,'loop'):''):'')+(r.partial?' · Partial trace':'');
  }
  if(r.paths)return issueCount(r.starts,'starting point')+' for '+r.address;
  if(action==='links')return r.total?issueCount(r.total,'formula')+' · '+issueCount(r.files,'file'):'No direct external references found';
  if(action==='spill')return spillHeadline(r)+(r.range?' in '+r.range:'');
  if(action==='excel')return r.checked?auditNumber(r.matched)+' of '+auditNumber(r.checked)+' results agree':'No comparable saved results';
  const s=r.suggestion;
  return s?agentDateTitle(s)+' · '+s.matched+' of '+s.checked+' agree · '+s.regressed+' lost':
    'No recommendation · '+r.reason.replaceAll('_',' ');
}
function investigationDetail(step,jump){
  const host=element('div','iv-detail'),{action,result:r}=step;
  const line=text=>host.append(element('p','',text));
  if(!r){line('This step supplied no evidence.');return host}
  if(r.sample?.length)host.append(agentResultTable('Starting groups',['Start','Issue','Group size'],
    r.sample.map(v=>[jump(v.address),v.kind,auditNumber(v.count)])));
  if(r.inputs?.length)host.append(agentResultTable('Shared inputs',['Shared input','Observed reads'],
    r.inputs.map(v=>[jump(v.address),issueInputDetail(v)])));
  for(const row of r.paths||[]){
    const path=element('div','iv-route');
    path.append(element('span','',row.kind));
    for(const [i,address] of issueRoute(row).entries()){
      if(i)path.append(element('span','','→'));
      path.append(address==='…'?address:jump(address));
    }
    host.append(path);
  }
  if(r.items?.length)host.append(agentResultTable(action==='spill'?'Spill obstructions':'Direct workbook links',
    ['Location','Type'],r.items.map(v=>[jump(v.address),action==='spill'?spillKinds[v.kind]:v.kind])));
  if(action==='excel')line('A stored error can match a recalculated error. '+r.held+' pending · '+r.unavailable+' unavailable.');
  if(action==='links')line('Only direct links in visible formulas were checked. No source files were opened.');
  if(action==='dates')line('Compared '+r.trials+' settings on copies. Verify the original date convention before changing it.');
  if(action==='spill')line(r.note||spillHelp[r.state]);
  if(action==='errors'||action==='differences'||r.paths){
    line(r.paths?'An arrow records a read. It does not establish the cause.':
      r.issues?'The trace shows up to four groups, starting with the largest.':'This trace covers visible results in the chosen sheets.');
  }
  return host;
}
function investigationEvidence(r,jump){
  const root=element('div','iv-evidence');
  const title=element('div','iv-caption');
  title.append(element('span','','Steps taken'),element('span','',r.steps+' of '+r.budget+' allowed'));
  root.append(title);
  for(const [i,step] of r.trail.entries()){
    const row=element('details','iv-step'),summary=element('summary');
    row.dataset.status=step.status;
    const explain=element('span','iv-why'),tag=element('span','iv-num',String(i+1).padStart(2,'0'));
    const prior=step.action==='error_path'?'errors':step.action==='saved_path'?'differences':'';
    let why=investigationTitles[step.action];
    if(prior)why=investigationRead(r,prior).focus==='selected'?'Trace the selected result':'Trace a sample result';
    explain.append(element('b','',why),element('span','',investigationLine(step)));
    summary.append(tag,explain);
    row.append(summary,investigationDetail(step,jump));root.append(row);
  }
  if(r.status==='budget')root.append(element('p','it-warning','Next check · '+investigationTitles[r.next]+'. Increase the limit to continue.'));
  if(r.status==='limited')root.append(element('p','it-warning','Some checks were unavailable or had limited visibility. Review the scope before using this result.'));
  return root;
}
function recoveryEvidence(data){
  const {search:s}=data,host=element('div','iv-proof');
  const saved=s.basis==='saved';
  const candidate=value=>s.calendar&&value!=null?changeCalendarEntry(s.calendar,value):String(value);
  const headline={
    proposed:'Only '+candidate(data.proposal?.edits[0].to)+' matches. Verified again on a new copy.',
    unresolved:saved?'No candidate matched all saved and expected results with no errors left.':
      'No candidate cleared every error and matched all expected results.',
    ambiguous:s.matches+' candidates match. Add another expected result to distinguish them.',
    incomplete:'At least one trial was unavailable. Check the values, visibility and data validation.'
  };
  const results=s.rows.some(v=>v.results);
  const amount=v=>v==null?'—':v.toLocaleString('en-US',{maximumSignificantDigits:15});
  const title=element('b','',headline[s.status]);title.setAttribute('role','status');
  host.dataset.status=s.status;
  host.dataset.results=String(results);host.dataset.saved=String(saved);
  if(saved)host.append(element('p','iv-constraint',auditNumber(s.different)+' of '+auditNumber(s.saved)+
    ' saved results differ before testing. Every visible result with a saved value must agree after the edit.'));
  if(s.calendar)host.append(element('p','iv-constraint','Excel '+s.calendar.dateSystem+' · '+s.calendar.resultType+' input · numeric results use original worksheet units.'));
  host.append(element('small','iv-scope','Candidate inputs for '+s.input));
  host.append(title,agentResultTable('Candidate evidence',
    [s.input,saved?'Errors / differences':'Errors left',...(results?['Result'+(s.goals===1?'':'s')]:[]),'Checks','Finding'],
    s.rows.map(row=>{
      const status={errors:'Errors remain',mismatch:'Wrong result',different:'Saved mismatch',unavailable:'Unavailable',match:'Match'}[row.status];
      const result=element('span','',(row.results||[]).map(amount).join(' · ')||'—');
      result.title=(row.results||[]).map(v=>v??'—').join(' · ');
      const label=element('span','',candidate(row.value));label.title=String(row.value);
      return [label,row.remaining==null?'—':auditNumber(row.remaining)+(saved?' / '+auditNumber(row.different):''),...(results?[result]:[]),
        row.passed==null?'—':row.passed+' / '+s.goals,element('b',row.status==='match'?'iv-hit':'',status)];
    })));
  return host;
}
