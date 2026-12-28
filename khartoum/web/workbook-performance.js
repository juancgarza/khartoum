'use strict';
// The proposed cleanup touches only stored, otherwise blank cell formats
// beyond the content and the reserved areas below. Never trim a string,
// drop a formula or expand a range to find candidates.
function cleanupSheet(s,index){
  const reason=s.chartSheet?'Chart sheet':s.hidden?'Hidden':sheetProtected(s)?'Protected':'';
  const plan={s,index,reason,addresses:[],stored:Object.keys(s.styles).length};
  if(reason||!plan.stored)return plan;
  const {content:end}=sheetFootprint(index,false);
  function reserve(r){
    if(!r)return;
    end.x=Math.max(end.x,r[2]);end.y=Math.max(end.y,r[3]);
  }
  for(const range of fixedArrays(s))reserve(range);
  for(const range of s.page?.areas||[])reserve(range);
  for(const table of sheetPivots(s))reserve(table.range);
  for(const table of s.whatIf||[])reserve(table.range);
  for(const check of s.validations||[])reserve(check.range);
  for(const entry of s.rules||[])for(const range of conditionalAreas(entry))reserve(range);
  for(const key of ['drawings','shapes','controls','slicers','plots'])for(const item of s[key]||[]){
    const [x,y]=pictureExtent(s,item);reserve([0,0,x,y]);
  }
  const hiddenX=new Set(hiddenAxis(s,'x')),hiddenY=new Set(hiddenAxis(s,'y'));
  for(const [addr,st] of Object.entries(s.styles)){
    const [x,y]=position(addr);
    if(x<=end.x&&y<=end.y||s.rows[y]?.[x]!=null&&s.rows[y][x]!==''||s.rowStyles?.[y]||s.columnStyles?.[x])continue;
    if(hiddenX.has(x)||hiddenY.has(y)||st.checkbox||st.locked!=null||st.hideFormula!=null||
      s.runs?.[addr]||s.readings?.[addr]||s.threads?.[addr]||s.notes?.[addr]||s.links?.[addr])continue;
    plan.addresses.push(addr);
  }
  return plan;
}
function cleanupPlan(){
  const sheets=book.sheets.map(cleanupSheet),used=new Set();
  for(const s of book.sheets)for(const key of ['styles','columnStyles','rowStyles']){
    for(const st of Object.values(s[key]||{}))if(st.styleName)used.add(styleKey(st.styleName));
  }
  const unused=(book.cellStyles||[]).filter(st=>st.builtinId==null&&!st.hidden&&!used.has(styleKey(st.name)));
  return {sheets,unused};
}
function cleanupLabel(n,label){
  return countLabel(n)+' '+label+(n===1?'':'s');
}
function applyCleanup(selection,unused){
  const plan=cleanupPlan();
  const edits=plan.sheets.filter(item=>selection.some(prior=>prior.s===item.s));
  const names=new Set(unused.map(item=>item.name));
  if(selection.length!==edits.length||edits.some(item=>{
    const before=selection.find(prior=>item.s===prior.s);
    return item.reason||before.addresses.length!==item.addresses.length||before.addresses.some((a,i)=>item.addresses[i]!==a);
  })||plan.unused.filter(item=>names.has(item.name)).length!==names.size)
    throw Error('The workbook changed. Reopen Check performance to review it again.');
  const count=edits.reduce((n,p)=>n+p.addresses.length,0);
  if(!count&&!names.size)throw Error('Choose what you want to remove.');
  change(()=>{
    for(const {s,addresses} of edits)for(const addr of addresses)delete s.styles[addr];
    if(names.size)book.cellStyles=book.cellStyles.filter(item=>!names.has(item.name));
  },true);
  const summary=[count&&cleanupLabel(count,'cell format'),names.size&&cleanupLabel(names.size,'unused style')];
  notice('Removed '+summary.filter(Boolean).join(' and ')+' · Undo to restore');
}
function workbookPerformance(){
  const {sheets,unused}=cleanupPlan();
  const picks=new Set();
  const ui=panel('Check performance','Optimize',()=>applyCleanup([...picks],remove.el.checked?unused:[]));
  ui.dialog.classList.add('performance-panel');
  const list=element('div','cleanup-list'),total=element('strong','cleanup-total');
  total.setAttribute('role','status');
  const remove=checkBox('Remove '+cleanupLabel(unused.length,'unused custom style'));
  remove.el.disabled=!unused.length;
  const controls=new Map();
  function refresh(){
    const n=[...picks].reduce((n,item)=>n+item.addresses.length,0),styles=remove.el.checked?unused.length:0;
    total.textContent=cleanupLabel(n,'blank-cell format')+' · '+cleanupLabel(styles,'unused style');
    ui.ok.disabled=!n&&!styles;
    ui.ok.textContent=picks.size>1?'Optimize selected sheets':picks.size?'Optimize sheet':'Remove styles';
  }
  function toggle(item,checked){
    if(checked)picks.add(item);else picks.delete(item);
    controls.get(item).checked=checked;refresh();
  }
  function choose(all){
    for(const [item,input] of controls)toggle(item,!input.disabled&&(all||item.s===current()));
  }
  const scope=group(action('Current sheet',()=>choose(false)),action('All eligible sheets',()=>choose(true)),
    action('None',()=>{for(const item of controls.keys())toggle(item,false)}));
  scope.classList.add('cleanup-scope');
  for(const item of sheets){
    const {s,addresses,stored,reason}=item;
    const row=element('div','cleanup-item'),n=addresses.length;
    const pick=checkBox(s.name),detail=element('small','',reason||
      (n?countLabel(n)+' of '+cleanupLabel(stored,'format'):'No excess formats'));
    controls.set(item,pick.el);pick.el.disabled=!n;
    pick.el.onchange=()=>toggle(item,pick.el.checked);
    row.append(pick.row,detail);
    if(n){
      const sample=addresses.slice(0,5).join(', ')+(n>5?'…':'');
      const inspect=action(sample,()=>{
        if(item.s!==current())switchTo(item.index);
        select(...position(addresses[0]));ui.dialog.close();
      });
      inspect.title='Inspect the first blank cell on '+s.name;
      row.append(inspect);
    }
    list.append(row);
  }
  const warning=element('p','cleanup-warning','Review these blank cells before optimizing. Fills, borders and space reserved for future input may be intentional. Entered values and formulas stay in place. Undo restores the changes.');
  const explanation=element('small','','Checks cell formatting beyond the content, tables and reserved areas. Hidden and protected sheets are skipped. Unused styles are checked across the entire workbook.');
  const preview=element('small','cleanup-names',unused.slice(0,4).map(st=>st.name).join(' · ')+(unused.length>4?'…':''));
  remove.el.onchange=refresh;
  ui.content.append(total,warning,scope,list,remove.row);
  if(unused.length)ui.content.append(preview);
  ui.content.append(explanation);
  choose(false);refresh();ui.open(scope.firstElementChild);
}
