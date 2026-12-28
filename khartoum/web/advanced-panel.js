"use strict";
function advancedPanel(){
  const prior=current().advanced,one=!activeBlock()&&a.x===b.x&&a.y===b.y;
  const table=one&&tableAt();
  const here=one?regionAround():rect();
  if(table?.totals)here[3]--;
  const suggested=(key,name)=>prior?.[key]?advancedLabel(prior[key]):lookupDefinition(name)?name:'';
  const prev=one?suggested('list','Database'):'';
  const list=textInput('List range',prev||selectionAddress(here));
  const criteria=textInput('Criteria range',suggested('criteria','Criteria'));
  criteria.placeholder='Optional · e.g. F1:H3';
  const to=textInput('Copy to',suggested('extract','Extract'));
  to.placeholder='An empty cell or a row of headings';
  const mode=selectInput('Action',[['filter','Filter the list in place'],['copy','Copy to another location']],
    prior?.hidden||!to.value?'filter':'copy');
  const unique=checkBox('Unique records only',prior?.unique),allow=checkBox('Replace existing output cells');
  const destination=labelled('Copy to',[to,element('small','analysis-hint','Use an empty cell for all columns. To choose columns, enter their headings on this sheet and select that row.'),allow.row]);
  const ui=panel('Advanced filter','Filter',submit),preview=element('div'),metrics=element('small','analysis-size');
  ui.dialog.classList.add('summary-panel','advanced-panel');
  metrics.setAttribute('aria-live','polite');
  const help=element('details','advanced-help');
  help.append(element('summary','','How to write criteria'),
    element('p','','Repeat a heading to set two limits, for example Sales above both >=500 and <=750. Use ? for one character or * for several. A text condition such as Pine matches names starting with Pine.'),
    element('p','','For an exact match, enter ="=Pine". For a calculation, leave the heading blank and refer to the first record, for example =C2>AVERAGE($C$2:$C$30). Dollar signs keep the comparison range fixed.'));
  let draft;
  function reset(){
    draft=null;ui.message.textContent='';preview.replaceChildren();metrics.textContent='';
    destination.hidden=mode.value!=='copy';
    ui.ok.textContent=destination.hidden?'Filter':'Copy';
    hint.textContent=destination.hidden?'Results stay fixed until you choose Data → Reapply filters.':'Copy values and number formats. The source stays in place.';
  }
  function build(){
    reset();
    if(!destination.hidden&&!to.value.trim())throw Error('Enter a destination on the current sheet.');
    const options={list:list.value,criteria:criteria.value,unique:unique.el.checked,copyTo:destination.hidden?'':to.value};
    if(!options.criteria.trim()&&!options.unique&&destination.hidden)throw Error('Enter a criteria range or choose Unique records only.');
    const result=advancedMatches(options);
    const {rows,total,dest,output,sample}=result;
    metrics.textContent=rows.length.toLocaleString('en-US')+' of '+total.toLocaleString('en-US')+' records · '+(dest?selectionAddress(dest):output.length+' columns');
    preview.append(trialGrid(sample));
    draft=result;
  }
  function show(){try{build()}catch(e){ui.message.textContent=e.message}}
  function submit(){
    if(!draft)build();
    applyAdvanced(draft,allow.el.checked);
  }
  const hint=element('small','analysis-hint');
  const select=action('Use selection',()=>{list.value=selectionAddress(here);reset()},'outline');
  ui.content.append(labelled('Action',[mode]),labelled('List range',[group(list,select)]),
    labelled('Criteria range',[criteria,element('small','analysis-hint','Include the headings. Conditions on the same row use AND. Separate rows use OR.')]),
    help,destination,unique.row,hint,group(action('Preview',show,'outline'),metrics),preview);
  ui.content.oninput=e=>{if(e.target===allow.el)ui.message.textContent='';else reset()};
  reset();ui.open(criteria.value?list:criteria);
}
