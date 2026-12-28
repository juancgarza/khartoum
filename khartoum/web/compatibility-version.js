'use strict';
// Run the workbook, including names, spill children and downstream formulas.
// Never apply the preview's caches or expose a concealed cell through it.
function previewCompatibilityVersion(version){
  const original=book,active=model,priorValues=values,report=testReport();
  const saved=importBaselines.has(importChecks.get(original))?recheckImport():null;
  try{
    book=cloneWithSnapshots(original);
    delete book.pendingResults;
    book.compatibilityVersion=version;
    values=[];model=freshModel();
    compareExcelModels(report,original,active,book,model);
    if(saved){
      const next=recheckImport();
      report.notes.push('Saved Excel results match in '+auditNumber(saved.matched)+' cells now and '+auditNumber(next.matched)+' after the change.');
    }
    if(report.held)report.notes.push('The preview includes pending edits. Applying the version will recalculate them.');
    report.held=0;
    return report;
  }finally{book=original;model=active;values=priorValues}
}

function compatibilityVersionPanel(review=false){
  const prior=book.compatibilityVersion??2;
  const versions=[[1,'Version 1 · Excel 2024 and earlier'],[2,'Version 2 · Microsoft 365']];
  const choose=selectInput('Compatibility version',versions,prior);
  const stage=element('div','office-view'),description=element('small'),status=element('small');
  status.setAttribute('role','status');
  const ui=panel('Compatibility version','Apply & recalculate',()=>{
    const version=Number(choose.value);
    if(version===prior)return;
    change(()=>{
      book.compatibilityVersion=version;
      if(version===2)book.warnBelowVersion=2;
      else delete book.warnBelowVersion;
    });
    if(review===true)ui.dialog.addEventListener('close',()=>compatibilityDialog('recheck'),{once:true});
  });
  ui.dialog.classList.add('office-test','version-test');
  const labels=value=>'Version '+value,preview=action('Preview changes',()=>{
    choose.disabled=preview.disabled=ui.ok.disabled=true;
    status.textContent='Recalculating a copy…';
    stage.replaceChildren();ui.message.textContent='';
    requestAnimationFrame(()=>requestAnimationFrame(()=>{
      try{
        if(!ui.dialog.open)return;
        const next=Number(choose.value),data=previewCompatibilityVersion(next);
        status.textContent=data.changes?auditNumber(data.changes)+' change'+(data.changes===1?'':'s')+' in this preview. Select an address to inspect the current workbook.':
          'No results changed in this preview.';
        if(data.issues.length)appendOfficeChanges(ui,stage,data.issues,[labels(prior),labels(next)]);
        for(const note of inspectionNotes(data,false))stage.append(element('small','',note));
      }catch(e){status.textContent='';ui.message.textContent=e.message||'Preview failed.'}
      finally{choose.disabled=preview.disabled=ui.ok.disabled=false}
    }));
  },'outline','Eye');
  const example=element('div','version-example');
  example.append(element('code','','=LEN("A🐎B")'));
  for(const [n] of versions){
    const value=element('span','',labels(n));
    value.append(element('strong','',n===1?'4':'3'));
    example.append(value);
  }
  function update(){
    const next=Number(choose.value);
    stage.replaceChildren();ui.message.textContent='';
    for(const [i,el] of [...example.querySelectorAll('span')].entries())el.classList.toggle('chosen',i+1===next);
    description.textContent=next===1?'A character such as 🐎 takes two positions. Slicing through the pair displays �.':
      'A character such as 🐎 takes one position. Variation selectors and combining marks still count separately.';
    preview.disabled=ui.ok.disabled=prior===next;
    status.textContent=prior===next?'This workbook uses '+labels(prior)+'. Select the other version to compare results.':
      'Preview a copy before applying. Pending formulas, dates and random values can also change.';
  }
  choose.onchange=update;
  ui.content.append(labelled('Workbook setting',[choose]),example,description,
    element('small','','Changes how LEN, MID, FIND, SEARCH and REPLACE count characters. Saved with .khartoum and .xlsx files.'),
    group(preview,status),stage);
  update();ui.open(choose);
}
