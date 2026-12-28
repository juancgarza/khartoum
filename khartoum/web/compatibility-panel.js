'use strict';
const auditNumber=n=>n.toLocaleString('en-US');
function officeMetrics(report){
  const el=element('div','office-metrics');
  for(const [title,n] of [['Formulas',report.formulas],['Matches',report.matched],['Changes',report.changes]]){
    const cell=element('div');
    cell.append(element('small','',title),element('strong','',auditNumber(n)));
    el.append(cell);
  }
  if(report.changes)el.classList.add('differences');
  return el;
}
function inspectionNotes(report,past){
  const notes=[...report.notes],plural=n=>n===1?'':'s';
  if(report.missing)notes.push(auditNumber(report.missing)+' formula cell'+plural(report.missing)+' had no comparable saved result.');
  if(report.skipped)notes.push(auditNumber(report.skipped)+' skipped. Import compares up to 250,000 formulas or eight million characters.');
  if(report.held)notes.push(auditNumber(report.held)+' pending result'+plural(report.held)+'. Use F9 to recalculate.');
  if(report.iteration)notes.push(auditNumber(report.iteration)+' cell'+plural(report.iteration)+' in circular calculations. Previous results can affect the next calculation.');
  if(report.hidden)notes.push(auditNumber(report.hidden)+' change'+plural(report.hidden)+' on hidden sheets or protected cells. Details are omitted.');
  if(report.unavailable||report.removed)notes.push(auditNumber(report.unavailable||report.removed)+' unavailable at the original addresses. Check renamed, missing, hidden or protected sheets and cells.');
  if(report.trailing)notes.push(auditNumber(report.trailing)+' result'+(report.trailing===1?' differs':'s differ')+' only in trailing spaces. Each dot marks a trailing space.');
  if(report.changes>report.issues.length+report.hidden+(report.removed||0))notes.push('Showing the first 500 visible changes.');
  if(past&&report.changes&&!report.recheck)notes.push('The file may contain stale results. Dates, random numbers and linked data can change on recalculation.');
  return notes;
}
function officeResultColumns(mode){
  return mode==='import'?['Saved','At import']:mode==='recheck'?['Saved','Current']:['Current','Reopened'];
}
function appendOfficeChanges(ui,view,items,labels){
  function jump(item){
    try{
      goTo("'"+item.sheet.replaceAll("'","''")+"'!"+item.cell);
      ui.dialog.close();
    }catch(e){ui.message.textContent=e.message}
  }

  const table=element('table','office-changes'),head=table.createTHead().insertRow(),body=table.createTBody();
  for(const key of ['Location','Check',...labels])head.append(element('th','',key));
  for(const item of items){
    const row=body.insertRow(),address=row.insertCell();
    if(item.sheet){
      const name=item.sheet+'!'+item.cell;
      const link=action(name,()=>jump(item));
      link.title=name;link.setAttribute('aria-label','Go to '+name);
      link.disabled=!book.sheets.some(s=>s.name===item.sheet&&!s.hidden&&selectableCell(s,...position(item.cell)));
      address.append(link);
    }else address.textContent='Workbook';
    row.insertCell().textContent=item.kind;
    for(const [i,key] of ['before','after'].entries()){
      const cell=row.insertCell();cell.dataset.label=labels[i];
      const value=String(item[key]??'')||'Empty';
      const suffix=item.kind==='Trailing spaces'&&value.match(/( +)"$/);
      if(!suffix){cell.textContent=value;continue}
      const n=suffix[1].length,dots=element('span','end-spaces','·'.repeat(n));
      dots.title=n+' trailing space'+(n===1?'':'s');
      dots.setAttribute('aria-label',dots.title);
      cell.append(value.slice(0,-n-1),dots,'"');
    }
  }
  const list=element('div','office-list');list.append(table);
  if(items.length>8){
    const search=textInput('Find a change','','search');
    search.placeholder='Filter by cell, sheet or value';
    search.onkeydown=e=>{if(e.key==='Enter')e.preventDefault()};
    search.oninput=()=>{
      const q=search.value.toLowerCase().trim();
      for(const tr of body.rows)tr.hidden=!tr.textContent.toLowerCase().includes(q);
    };
    view.append(search);
  }
  view.append(list);
}

function compatibilityDialog(atImport=false){
  const imported=importChecks.get(book);
  const ui=panel('Excel compatibility','Done');
  ui.dialog.classList.add('office-test');
  const title=element('strong','office-title',book.name);
  const incoming=action('At import',()=>show('import')),outgoing=action('Test XLSX',()=>show('test'));
  const recheck=action('Recheck',()=>show('recheck'));
  const nav=group(title,flexSpace(),incoming,recheck,outgoing),view=element('div','office-view');
  incoming.hidden=!imported;recheck.hidden=!importBaselines.has(imported);
  ui.content.append(nav,view);
  let check,display,mode;
  const save=action('Download tested XLSX',()=>{
    if(check)download(book.name+'.xlsx',check.bytes,officeMime(false));
  },'primary','Download');
  const report=action('Add report sheet',()=>{
    try{
      const cols=officeResultColumns(mode);
      const rows=display.issues.map(row=>[row.sheet||'',row.cell||'',row.kind,row.before,row.after]);
      for(const note of inspectionNotes(display,mode!=='test'))rows.push(['','','Note',note,'']);
      addQuerySheet({columns:['Sheet','Cell','Check',...cols],rows},null,'Compatibility');
      ui.dialog.close();
    }catch(e){ui.message.textContent=e.message}
  },'outline','Sheet');
  ui.ok.className='outline';
  ui.footer.replaceChildren(report,flexSpace(),ui.ok,save);
  function draw(data,past){
    display=data;
    view.replaceChildren(officeMetrics(data));
    const name=data.recheck?'saved formula results match now.':past?'saved formula results matched when the file opened.':
      'cell results matched after Khartoum reopened the exported copy.';
    const status=element('p','',auditNumber(data.matched)+' of '+auditNumber(data.checked)+' '+name);
    status.setAttribute('role','status');
    view.append(status);
    if((past||data.recheck)&&data.changes&&importBaselines.has(imported)){
      view.append(action('Trace saved differences…',()=>{
        ui.dialog.close();agentWorkbench('issues',{issueBasis:'saved'});
      },'outline','ListTree'));
    }
    if(data.recheck){
      const delta=element('div','office-delta');
      delta.append(element('span','',auditNumber(data.improved)+' newly matching'),
        element('span','',auditNumber(data.regressed)+' newly different'));
      const dates=action('Date & region…',()=>{ui.dialog.close();dateOrderPanel(true)},'outline');
      const links=action('Workbook links…',()=>{ui.dialog.close();workbookLinksPanel()},'outline');
      const version=action('Compatibility version…',()=>{ui.dialog.close();compatibilityVersionPanel(true)},'outline');
      const compare=action('Compare date settings…',()=>{ui.dialog.close();agentWorkbench('dates')},'outline','FileClock');
      view.append(delta,group(...(data.changes?[compare]:[]),dates,version,links));
    }
    const notes=inspectionNotes(data,past);
    if(notes.length){
      const list=element('ul','office-warnings');
      for(const note of notes)list.append(element('li','',note));
      view.append(list);
    }
    if(data.issues.length)appendOfficeChanges(ui,view,data.issues,officeResultColumns(mode));
    if(data.counts.length){
      const details=element('details'),table=element('table','office-counts'),head=table.createTHead().insertRow(),body=table.createTBody();
      details.append(element('summary','','Workbook features'),table);
      for(const title of ['Feature','Current','Reopened'])head.append(element('th','',title));
      for(const item of data.counts){
        const tr=body.insertRow();
        for(const text of item)tr.insertCell().textContent=text;
      }
      view.append(details);
    }
    const scope=data.recheck?'Compares readable formulas at the original sheet names and addresses. Edits and moved cells can change the results.':
      past?'This snapshot shows the original addresses. Later edits are excluded.':
      'This local test checks results, formulas, array sizes and feature counts. Layout and behavior in Excel may differ.';
    view.append(element('small','',scope+' Text and types must agree. Numeric tolerance is 1 part per billion, with an absolute floor of 10⁻⁹.'));
    report.hidden=!data.issues.length&&!notes.length;
    save.hidden=past;
  }
  function show(next){
    mode=next;
    ui.message.textContent='';
    for(const [button,name] of [[incoming,'import'],[recheck,'recheck'],[outgoing,'test']])
      button.setAttribute('aria-pressed',String(mode===name));
    view.scrollTop=0;
    if(mode==='import')return draw(visibleImportReport(imported),true);
    if(mode==='recheck')return draw(recheckImport(imported),true);
    if(check)return draw(check.report,false);
    save.hidden=report.hidden=true;
    const status=element('p','','Testing an XLSX copy in memory…');status.setAttribute('role','status');
    view.replaceChildren(status);
    requestAnimationFrame(()=>requestAnimationFrame(()=>{
      if(!ui.dialog.open||mode!=='test'||check)return;
      try{check=inspectExcelExport();draw(check.report,false)}
      catch(e){view.replaceChildren();ui.message.textContent=e.message||'Could not test the export.'}
    }));
  }
  const repeat=atImport==='recheck'&&!recheck.hidden;
  ui.open(repeat?recheck:atImport&&imported?incoming:outgoing);
  show(repeat?'recheck':atImport&&imported?'import':'test');
}

function addExcelSettingsPreview(ui,{order,system,language,region}){
  const status=element('small','','Recalculate a copy and compare it with the results saved in Excel.');
  status.setAttribute('role','status');
  const fields=[order,system,language,region];
  const preview=action('Preview matches',()=>{
    preview.disabled=ui.ok.disabled=true;
    status.textContent='Recalculating a copy…';
    requestAnimationFrame(()=>requestAnimationFrame(()=>{
      try{
        if(!ui.dialog.open)return;
        const current=recheckImport(),after=previewExcelSettings({
          dateOrder:order.value,date1904:system.value==='1904',calendarLanguage:language.value,region:region.value
        });
        const show=r=>auditNumber(r.matched)+' of '+auditNumber(r.checked);
        status.textContent=show(current)+' match now. '+show(after)+' match in the preview.'+
          (current.held?' Preview includes pending formulas.':'')+' Original addresses only.';
      }catch(error){status.textContent=error.message||'Preview failed.'}
      finally{preview.disabled=ui.ok.disabled=false}
    }));
  },'outline');
  for(const field of fields)field.addEventListener('change',()=>{status.textContent='Preview the new settings before applying.'});
  ui.content.append(group(preview),status);
}
