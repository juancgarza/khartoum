'use strict';
function spillPreviewContent({plan,report},host){
  const {area,edits}=plan,[l,t,r,d]=area,{cleared,changed,result,samples}=report;
  const heading=element('strong','spill-title',selectionAddress(area)+' · '+linkCount(cleared,'error')+' cleared · 0 new');
  const count=linkCount(edits.length,'dependent formula')+' updated · '+linkCount(changed,'other result')+' changed';
  const truncated=result.length<d-t+1||result[0].length<r-l+1;
  const caption=truncated?'First '+result.length+' rows × '+result[0].length+' columns':'Preview';
  const data=agentResultTable('Proposed spill',['',...result[0].map((_,x)=>col(l+x))],
    result.map((line,y)=>[t+y+1,...line.map(agentCellLabel)]));
  const card=element('div','spill-summary');
  card.append(heading,element('span','spill-note',count));
  host.append(card);
  if(truncated)host.append(element('small','spill-muted',caption));
  host.append(data);
  if(!samples.length)return;
  const list=element('div','spill-effects');
  const page=6;
  function draw(start){
    list.replaceChildren();
    for(const {address,before,after,edit} of samples.slice(start,start+page)){
      const row=group(element('code','',address),flexSpace(),agentCellLabel(before),element('span','spill-muted','→'),agentCellLabel(after));
      if(!edit){list.append(row);continue}
      const box=element('details'),title=element('summary');
      title.append(row);
      title.title='Show formula changes';
      box.append(title,element('code','spill-source',edit.before),element('code','spill-source revised',edit.next));
      list.append(box);
    }
    if(samples.length>page){
      const prev=action('Previous changes',()=>draw(start-page),'outline'),next=action('Next changes',()=>draw(start+page),'outline');
      prev.disabled=!start;next.disabled=start+page>=samples.length;
      list.append(group(prev,element('small','spill-muted',start+1+'–'+Math.min(start+page,samples.length)+' of '+samples.length),next));
    }
  }
  draw(0);
  host.append(list);
  if(changed>samples.length)host.append(element('small','spill-muted','More results changed than shown here. All formula edits are listed.'));
}
// Moving a formula is a worksheet action. No agent token or recipe can
// reach this function. Back, Close and a new revision cancel the trial.
function reviewSpillMove(w,{shape,summary},requireCurrent){
  requireCurrent();
  const session=agentRevision(),{origin}=summary,controller=new AbortController(),{signal}=controller;
  const move=w.move={cancel:()=>controller.abort()};
  const guard=()=>{
    requireCurrent();
    agentRequire(w===spillWindow&&w.move===move&&w.tool.isConnected&&sameAgentRevision(session),spillMoved);
  };
  const destination=textInput('Target cell'),checkCell=textInput('Check cell'),expected=textInput('Expected number');
  const controls=[destination,checkCell,expected];
  const status=element('p','spill-note'),preview=element('div','spill-preview');
  status.setAttribute('role','status');
  const back=action('Back',()=>{w.refresh()},'outline','ChevronLeft');
  const find=action('Find space',suggest,'outline','Search');
  const test=action('Preview move',()=>run(false),'outline','Play');
  const commit=action('Move formula',()=>run(true),'primary','ArrowRight');
  commit.disabled=true;
  const adjust=element('details','spill-check');
  adjust.append(element('summary','','Check a result before moving'),group(checkCell,expected));
  const top=group(back,element('strong','spill-title','Move '+origin));
  const intro=element('p','spill-note','Move only the formula and update direct references. Keep the existing cells, merges and formatting in place.');
  const input=group(agentField('Target cell',destination),find);
  input.classList.add('spill-address');
  w.content.replaceChildren(top,intro,input,adjust,group(test,commit),status,preview);
  w.content.scrollTop=0;
  let review=null,busy=false;
  function tell(message,error=false){
    status.textContent=message;
    status.classList.toggle('aw-error',error);
  }
  function reset(){
    review=null;commit.disabled=true;preview.replaceChildren();tell('');
    w.proposed=null;paintSpill();
  }
  function suggest(){
    reset();
    const room=spillSpace(agentScope(),shape);
    destination.value=room?ref(room[0],room[1]):'';
    tell(room?'Suggested range '+selectionAddress(room)+'. Preview to check the result.':'No nearby space found. Enter a cell on this sheet.',!room);
  }
  function requirement(){
    let address=checkCell.value.trim();
    if(!address&&!expected.value.trim())return;
    agentRequire(address&&expected.value.trim(),'Fill in both check fields or clear both.');
    if(!address.includes('!'))address=quoteSheet(current().name)+'!'+address;
    const point=agentScope().point(address);
    return {address:point.address,expected:agentNumber(expected.value)};
  }
  function matched(review,check){
    if(!check)return '';
    const {items:[result]}=agentCheckCells({...agentScope(),calc:review.test},{checks:[check]});
    agentRequire(result.passed,check.address+' would be '+agentDisplay(result.actual)+'. Expected '+check.expected+'.');
    return check.address+' = '+check.expected+' verified. ';
  }
  async function run(apply){
    if(busy)return;
    busy=true;
    for(const input of [...controls,find,test,commit])input.disabled=true;
    try{
      guard();
      const target=destination.value.trim(),check=requirement();
      if(apply){
        agentRequire(review&&target===review.destination&&sameAgentData(check,review.check),spillMoved);
        matched(review,check);
        tell('Verifying the preview…');
        const [x,y]=review.plan.area;
        await applySpillMove(review,signal,guard);
        w.close();select(x,y);focusGrid();
        notice('Moved '+origin+' to '+ref(x,y)+'. Undo to restore it.');
      }else{
        reset();
        const copy=await previewSpillMove(origin,target,signal,guard,tell);
        guard();
        spillPreviewContent(copy,preview);
        w.proposed=copy.plan.area;paintSpill();
        const message=matched(copy,check);
        review={...copy,check};
        tell(message+'Preview only. Move formula applies all changes in one undo step.');
      }
    }catch(error){
      review=null;
      if(!signal.aborted)tell(error instanceof WorkbookToolError?error.message:'Could not verify this move. Check the workbook and try again.',true);
    }finally{
      busy=false;
      if(!signal.aborted){
        for(const input of [...controls,find,test])input.disabled=false;
        commit.disabled=!review;
        w.fit();
      }
    }
  }
  for(const input of controls){
    input.addEventListener('input',reset);
    input.onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();run(false)}};
  }
  suggest();w.fit();destination.focus();destination.select();
}
