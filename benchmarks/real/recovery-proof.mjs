// A blind localization followed by a constrained choice. No search for a
// better target after a miss. Original inputs, cells, addresses and result
// values never leave the worker. All stored receipts contain counts only.
import assert from 'node:assert/strict';
import {windowFor} from './change-map.mjs';
const grant={formulas:true,tools:['investigate','trace_issues','error_cells','check_links',
  'inspect_spill','check_excel','preview_inputs','check_cells','preview_recovery']};
const clock=46383.25;
const options={location:'first shared saved input',factors:[0.5,1,1.5],tolerance:1e-9};
const number=v=>Number.isSafeInteger(v)&&v>=0;
function questions({tab,cell,outputs},{names,cells},value,ordinal){
  // The two expected answers are from the original Office XML, never
  // from Khartoum's own recalculation or its import comparison.
  const name=names[tab],target=windowFor(name,cell);
  const saved=new Map(cells.filter(([i,,t])=>i===tab&&t===1).map(([,k,,x])=>[k,+x]));
  const checks=outputs.map(k=>{
    const expected=saved.get(k);
    assert(Number.isFinite(expected)&&expected!==0);
    return {address:windowFor(name,k).address,expected,tolerance:options.tolerance*Math.max(1,Math.abs(expected))};
  });
  assert.equal(new Set([cell,...outputs]).size,3);
  const values=options.factors.map(f=>f*value);
  assert(values.every(Number.isFinite)&&new Set([0,...values]).size===4);
  const n=ordinal%values.length;
  values.push(...values.splice(0,n));
  const hit=s=>s===target.address||s===name+'!'+target.target;
  return {value,hit,values,checks};
}
function summary(session){
  // Supply no focus, hint, desired answer or candidate. Cross-check the
  // actions independently using the public read interface.
  const r=session.call('investigate',{});
  assert(r.steps===r.trail.length&&r.steps<=8);
  const row=name=>r.trail.find(s=>s.action===name)?.result;
  const errors=session.call('error_cells',{limit:1}).total;
  const links=session.call('check_links',{limit:1});
  const saved=r.original?session.call('check_excel',{limit:1}):null;
  const differences=saved?saved.checked-saved.matched:0;
  const input=row('differences')?.inputs||[];
  if(row('links'))for(const k of ['total','files'])assert.equal(row('links')[k],links[k]);
  if(row('excel'))for(const k of ['checked','matched','unavailable','held'])assert.equal(row('excel')[k],saved[k]);
  if(row('errors')&&!row('errors').partial)assert.equal(row('errors').issues,errors);
  if(row('differences')){
    const d=session.call('trace_issues',{basis:'saved',includeInputs:true,limit:1});
    assert.deepEqual(input,d.inputs);
    assert.equal(d.issues,row('differences').issues);
    if(!d.partial)assert.equal(d.issues,differences);
  }
  const measured=!!(row('excel')&&row('errors')&&!row('errors').partial&&saved.checked&&!saved.held&&!saved.unavailable);
  const clean=measured&&!errors&&!differences;
  assert(number(errors)&&number(differences)&&input.length<=8);
  return {r,errors,differences,input,clean};
}
function verifyTrials(session,input,checks,values,answer,meta={}){
  const {search,proposal}=answer;
  assert.equal(search.input,input);assert.equal(search.basis,'saved');
  assert.deepEqual(search.rows.map(r=>r.value),values);
  const watch=checks.map(c=>c.address);
  const canonical=proposal?proposal.watch.map(w=>w.address):watch;
  assert.equal(canonical.length,checks.length);
  const job={format:'khartoum.recipe/v1',steps:[
    {tool:'trace_issues',args:{basis:'errors',requireClean:true}},
    {tool:'trace_issues',args:{basis:'saved',requireClean:true}},
    {tool:'check_cells',args:{checks:checks.map((c,i)=>({...c,address:canonical[i]}))}}
  ]};
  const matches=[];
  for(const row of search.rows){
    if(row.status==='unavailable')continue;
    const edits=[{address:input,value:row.value,...meta}];
    const trial=session.call('preview_inputs',{edits,watch});
    if(!trial.proposal){assert.notEqual(row.status,'match');continue}
    // Re-evaluate the independent recipe on a new copy, using only the
    // existing one-at-a-time preview and review operations.
    const proof=session.checkPlan(trial.proposal,job);
    const [errors,different,checkpoint]=proof.after.steps.map(s=>s.result);
    assert.deepEqual([row.remaining,row.different,row.passed],[errors.issues,different.issues,checkpoint.passed]);
    assert.equal(row.status==='match',proof.after.checks.ok);
    if(proof.after.checks.ok)matches.push(trial.proposal);
  }
  assert.equal(search.matches,matches.length);
  const status=matches.length>1?'ambiguous':search.rows.some(r=>r.status==='unavailable')?'incomplete':
    matches.length?'proposed':'unresolved';
  assert.equal(search.status,status);
  if(status!=='proposed'){
    assert.equal(proposal,null);assert.equal(answer.checks,null);return null;
  }
  assert.deepEqual(proposal,matches[0]);
  assert.deepEqual(answer.checks,job);
  const checked=session.checkPlan(proposal,answer.checks);
  assert(checked.before.checks.failed>0&&checked.after.checks.ok&&checked.edits===1&&checked.newErrors===0);
  assert.equal(checked.after.steps[2].result.passed,2);
  assert.equal(proposal.edits.length,1);assert.equal(proposal.edits[0].address,input);
  return {edit:proposal.edits[0],passed:checked.after.checks.passed};
}
function exercise(create,bytes,zeroed,record,truth,original,index){
  const {openWorkbook,WorkbookToolError}=create();
  const reference=summary(create().openWorkbook(bytes,'xlsx','Review',grant,clock));
  const session=openWorkbook(zeroed,'xlsx','Review',grant,clock),changed=summary(session);
  // Only after the blind report is frozen do we consult the ground truth.
  const {hit,value,values,checks}=questions(record,truth,original,index);
  const rank=changed.input.findIndex(r=>hit(r.address))+1;
  const item={
    clean:+reference.clean,originalLead:+!!reference.input.length,originalErrors:+!!reference.errors,
    originalDifferences:+!!reference.differences,alteredErrors:+!!changed.errors,alteredDifferences:+!!changed.differences,
    limited:+(changed.r.status!=='complete'),silent:+(!changed.errors&&!!changed.differences),
    offered:+!!changed.input.length,found:+!!rank,first:+(rank===1),
    tested:0,incomplete:0,ambiguous:0,unresolved:0,refused:0,exact:0,wrong:0,checks:0,control:0,controlRefused:0,controlProposal:0,
    calendar:0,chain:0,calendarExact:0,chainExact:0,silentExact:0
  };
  if(changed.input.length){
    const {address:input,calendar,starts,reads}=changed.input[0];
    const meta=calendar?{calendar}:{};
    item.calendar=+!!calendar;item.chain=+(starts===1);
    assert(starts>=2||(starts===1&&reads>1));
    for(const control of [false,true]){
      const candidates=control?values.filter(v=>v!==value):values;
      let answer;
      try{answer=session.call('preview_recovery',{basis:'saved',input,checks,values:candidates,...meta})}
      catch(e){
        if(!(e instanceof WorkbookToolError))throw e;
        item[control?'controlRefused':'refused']=1;
        continue;
      }
      const proof=verifyTrials(session,input,checks,candidates,answer,meta);
      if(control){item.control=1;item.controlProposal=+!!proof;continue}
      item.tested=1;
      if(proof){
        const {edit,passed}=proof;
        item[hit(edit.address)&&edit.from===0&&edit.to===value?'exact':'wrong']=1;
        item.checks=passed;
      }else item[answer.search.status]=1;
    }
  }
  item.calendarExact=item.calendar*item.exact;item.chainExact=item.chain*item.exact;
  item.silentExact=item.silent*item.exact;
  // The agent must not consume or alter an input in any branch.
  assert.deepEqual(session.call('investigate',{}),changed.r);
  return item;
}
export {questions,summary,verifyTrials,exercise,clock,options,grant};
