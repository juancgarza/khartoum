'use strict';
// Only the worksheet offers an apply button. The headless agent can check
// freshness but cannot approve a refresh, choose a data source or write cells.
function agentRefreshPanel({session,view,draft,run,mode,note,subtitle,jump,bottom,message,dialog,changeLabel,signal}){
  const entries=agentLinkedResults();
  agentRequire(entries.length,'Choose a visible linked result with no hidden or filtered rows.');
  const match=draft.refreshTarget&&entries.find(e=>sameAgentData(e.args,draft.refreshTarget));
  const target=match||entries.find(e=>e.active)||entries[0];
  const select=selectInput('Linked result',entries.map((e,i)=>[i,e.title]),entries.indexOf(target));
  const viewResults=element('div','aw-refresh-result');
  const preview=run('Preview changes',()=>{
    clear();
    const args=draft.refreshTarget=entries[select.selectedIndex].args;
    present(reviewAgentRefresh(args));
  },'primary','RefreshCw');
  const back=action('Back',()=>mode(draft.refreshFrom||'inspect'),'outline','ArrowLeft');
  const header=group(agentField('Linked result',select),preview);
  header.classList.add('aw-rule-source','aw-refresh-select');
  const help=note('Rebuild one result from current workbook inputs, then recalculate a copy at the same time as your sheet. Other linked tables keep their saved values.');
  view.append(subtitle('Preview refresh'),help,header,viewResults);
  select.onchange=clear;clear();
  function clear(){
    message.textContent='';viewResults.replaceChildren();
    bottom('Local preview only. No files or databases are opened.',back);
  }
  function table(title,ids,review){
    if(!ids.length)return;
    let offset=0;
    const size=8,area=element('div'),slot=element('div');
    const range=element('span','aw-hint');
    range.setAttribute('role','status');
    const previous=action('Previous',()=>{offset-=size;render()},'outline','ChevronLeft');
    const next=action('Next',()=>{offset+=size;render()},'outline','ChevronRight');
    const titleRow=group(subtitle(title),element('div','grow'),range);
    titleRow.classList.add('aw-refresh-pages');
    if(ids.length>size)titleRow.append(previous,next);
    function render(){
      const rows=refreshReviewPage(review,ids,offset,size);
      range.textContent=auditNumber(offset+1)+'–'+auditNumber(offset+rows.length)+' of '+auditNumber(ids.length);
      previous.disabled=offset===0;next.disabled=offset+size>=ids.length;
      slot.replaceChildren(agentResultTable(title,['Cell','Now','Proposed','Change'],rows.map(row=>{
        const proposed=agentCellLabel(row.after);
        if(row.after.type!=='error')proposed.classList.add('aw-changed');
        return [jump(row.address),agentCellLabel(row.before),proposed,changeLabel(row,review.test)];
      })));
    }
    render();area.append(titleRow,slot);viewResults.append(area);
  }
  function present(review){
    const {result,direct,other,newErrors,clearedErrors}=review;
    const counts=element('div','aw-counts');
    for(const [label,value] of [['Result cells',direct.length],['Other cells',other.length],
      ['New errors',newErrors],['Errors cleared',clearedErrors]]){
      const part=element('div');
      part.append(element('span','',label),element('b',label==='New errors'&&value?'aw-error':'',auditNumber(value)));
      counts.append(part);
    }
    const size=(r,c)=>auditNumber(r)+' rows × '+auditNumber(c)+' columns';
    const shape=element('div','aw-hint',size(result.rows,result.columns)+'  →  '+size(result.refreshedRows,result.refreshedColumns)+
      ' · '+auditNumber(result.affected)+(result.affected===1?' data row differs':' data rows differ')+' · '+
      auditNumber(result.errors)+(result.errors===1?' query error':' query errors'));
    shape.setAttribute('role','status');
    viewResults.append(counts,shape);
    if(!review.changed&&!result.failed){
      viewResults.append(note('This result is up to date. All '+auditNumber(result.checked)+' positions match, including the headers.'));
      return;
    }
    if(!review.changed&&result.failed)viewResults.append(note('Visible values are unchanged. Review the query errors or changes in the result dimensions before continuing.'));
    const conditions=element('div','aw-plan-checks');
    viewResults.append(conditions);
    const ack=newErrors||result.errors?checkBox('I’ve reviewed the errors in this refresh',false):null;
    let busy=false;
    const apply=action('Apply refresh',async()=>{
      if(busy||signal.aborted)return;
      busy=true;update();message.textContent='';
      try{
        await applyReviewedRefresh(review,signal);
        dialog.close();notice('Refreshed '+(result.table||result.sheet)+' · Undo to restore the previous result');
      }catch(error){if(!signal.aborted)message.textContent=error.message}
      finally{busy=false;update()}
    },'primary','Check');
    function update(){
      select.disabled=preview.disabled=conditions.inert=busy;
      if(ack)ack.el.disabled=busy;
      apply.disabled=busy||!!(ack&&!ack.el.checked)||!!(review.requirement&&!review.requirement.results?.after.checks.ok);
    }
    table('Linked result changes',direct,review);
    table('Other visible changes',other,review);
    if(ack){ack.el.onchange=update;viewResults.append(ack.row)}
    agentPlanPanel({review,session,draft,host:conditions,update,message,evaluate:runRefreshChecks});
    bottom('Review visible changes. Undo restores the linked result in one step.',back,apply);
  }
}
