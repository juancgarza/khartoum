'use strict';
// Keep one selected address across the compact sheet map, the paged
// list and the round trip through an explanation.
function rangeReviewResults(ctx,state,guard){
  const {data,baselineFile}=state;
  const {view,session,draft,mode,scope,run,jump,note,bottom}=ctx;
  const {range:[l,t,r,d]}=scope.area(data.range);
  const root=element('div','wm-review');
  const title=element('div','wm-title');
  const total=data.changed+' '+(data.changed===1?'change':'changes');
  title.append(element('h3','',total+' in '+data.range),
    element('small','',baselineFile.name+' → '+book.name+(data.tolerance?' · Tolerance '+data.tolerance:'')));
  const rules={unchanged:'unchanged',formulas:'without formula edits',errors:'without new errors',values:'with equal values'};
  const verdict=element('span',data.ok?'aw-ready':'aw-error',data.passed+' of '+data.checked+' cells '+rules[data.rule]);
  const edit=action('Edit comparison',()=>{
    delete state.data;delete state.focus;delete state.show;mode('rangeCompare');
  },'outline','Pencil');
  const head=group(title,verdict,edit);head.classList.add('wm-head');
  const filters=element('div','wm-filters'),work=element('div','wm-work');
  filters.setAttribute('role','group');filters.setAttribute('aria-label','Show changes');
  const detail=element('div','wm-detail');detail.setAttribute('aria-live','polite');
  const status=element('small','aw-hint');status.setAttribute('role','status');
  const amounts=checkBox('Include numbers and logical values in Excel',state.include||false);
  amounts.el.onchange=()=>{state.include=amounts.el.checked};
  const foot=group(status,element('div','grow'),amounts.row);foot.classList.add('wm-foot');
  const saved=element('small','wm-cache',rangeSavedSummary(data));
  if(data.savedResults.earlier.different||data.savedResults.current.different)saved.classList.add('aw-error');
  root.append(head,filters,work,detail,foot,saved);view.append(root);
  const recipe=rangeRecipe(data);
  const add=run('Add to recipe',()=>{
    guard();
    const existing=draft.steps||[];
    agentRequire(!draft.baselineFile||draft.baselineFile===baselineFile||!agentNeedsBaseline(existing),
      'This recipe already has another baseline. Save this check separately or remove that step first.');
    draft.steps=agentDraftSteps(session,{...recipe,steps:[...existing,...recipe.steps]});
    draft.baselineFile=baselineFile;draft.result=null;mode('recipes');
  },'outline','ListRestart');
  const save=run('Save recipe',()=>{
    guard();download('Compare range.khrecipe.json',JSON.stringify(recipe,null,2)+'\n','application/json');
  },'outline','FileDown');
  const excel=run('Excel report',()=>{
    guard();download('Range comparison.xlsx',snapshotReportBytes(rangeReport(data,!!state.include)),officeMime(false));
  },'outline','Sheet');
  bottom('Recipes check the entire range and list failures. Excel includes all changes.',add,save,excel);
  const entries=new Map(data.items.map(v=>[v.address.slice(v.address.lastIndexOf('!')+1),v]));
  const size=6;
  const first=data.items.find(v=>!v.passed)||data.items[0];
  if(!data.failed)state.show='all';
  state.show??='all';
  state.focus??=first?.address;
  const toggles=new Map();
  for(const [key,name,n] of [['all','All',data.changed],['inputs','Inputs',data.inputs],['formulas','Formulas',data.formulas],
    ['results','Results',data.results],['errors','Errors',data.newErrors+data.clearedErrors],['failed','Failed',data.failed]]){
    const btn=action('',()=>{
      state.show=key;state.focus=null;paint();
    },'wm-filter');
    btn.dataset.show=key;btn.setAttribute('aria-label',name+' ('+n+')');
    btn.append(element('b','',n),element('span','',name));
    btn.title=key==='results'?'Changed result or additional array output':key==='errors'?data.newErrors+' new · '+data.clearedErrors+' cleared':
      key==='failed'?rangeReviewRules[data.rule]:name;
    btn.disabled=!n&&key!=='all'&&key!==state.show;
    filters.append(btn);toggles.set(key,btn);
  }
  function style(v){return v.newError?'error':v.formulaChanged?'formula':v.kind==='result'?'result':'input'}
  const short=v=>v.address.slice(v.address.lastIndexOf('!')+1);
  function select(row,part){
    state.focus=row.address;
    paint();
    work.querySelector(part+'[aria-pressed=true]')?.focus({preventScroll:true});
  }
  function display(row){
    const format=changeFormatter(scope,row.address);
    const text=latest=>{
      const value=latest?row.current:row.earlier;
      return value==null?rangeLiteral(row,latest):format(value);
    };
    const same=text(false)===text(true)&&row.valueChanged;
    const pair=same?rangeLiteral(row,false)+' → '+rangeLiteral(row,true):text(false)+' → '+text(true);
    const delta=row.difference==null?'':format(row.difference,true);
    return {pair,delta:delta.endsWith('%')?delta.slice(0,-1)+' pp':delta};
  }
  // A large range uses a moving 8 × 7 window around the selected cell.
  // Pagination reaches every change without mounting thousands of controls.
  function mapAt(row,shown){
    const [cx,cy]=position(short(row)),cols=Math.min(8,r-l+1),rows=Math.min(7,d-t+1);
    const left=Math.max(l,Math.min(cx-Math.floor(cols/2),r-cols+1)),top=Math.max(t,Math.min(cy-Math.floor(rows/2),d-rows+1));
    const card=element('div','wm-map-card'),grid=element('div','wm-map');
    const window=selectionAddress([left,top,left+cols-1,top+rows-1]);
    grid.setAttribute('role','group');grid.setAttribute('aria-label','Change map '+window);
    grid.style.setProperty('--cols',cols);grid.style.setProperty('--rows',rows);
    grid.append(element('span'));
    for(let x=left;x<left+cols;x++)grid.append(element('span','wm-axis',col(x)));
    for(let y=top;y<top+rows;y++){
      grid.append(element('span','wm-axis',y+1));
      for(let x=left;x<left+cols;x++){
        const address=ref(x,y),v=entries.get(address);
        if(!v||!shown.has(v)){grid.append(element('span',v?'wm-other':'wm-blank'));continue}
        const mark=v.newError?'!':v.clearedError?'✓':v.formulaChanged?'ƒ':v.kind==='result'?'Δ':'I';
        const tile=action(mark,()=>select(v,'.wm-tile'),'wm-tile');
        tile.title=address+' · '+rangeReviewLabel(v);tile.dataset.kind=style(v);
        tile.setAttribute('aria-label',tile.title);tile.setAttribute('aria-pressed',String(v===row));
        grid.append(tile);
      }
    }
    const key=element('div','wm-key');
    for(const [kind,mark] of [['input','I  Input'],['formula','ƒ  Formula'],['result','Δ  Result']]){
      const code=element('span','',mark);code.dataset.kind=kind;key.append(code);
    }
    if(data.newErrors+data.clearedErrors)key.append(element('span','aw-error','! New · ✓ Cleared'));
    card.append(grid,key);
    return card;
  }
  function paint(){
    for(const [key,btn] of toggles)btn.setAttribute('aria-pressed',String(state.show===key));
    const items=rangeReviewItems(data.items,state.show);
    const pos=Math.max(0,items.findIndex(v=>v.address===state.focus)),row=items[pos];
    work.replaceChildren();detail.replaceChildren();detail.hidden=!row;
    if(!row){
      status.textContent=auditNumber(data.checked)+' cells checked';
      const text=state.show==='failed'?'Every cell passed this check. Select All to see allowed changes.':
        'No inputs, formulas or results changed within the comparison settings.';
      work.append(note(text));return;
    }
    state.focus=row.address;
    const start=Math.floor(pos/size)*size,end=Math.min(start+size,items.length);
    const map=mapAt(row,new Set(items)),list=element('div','wm-list');
    list.setAttribute('role','group');list.setAttribute('aria-label','Changed cells');
    for(const v of items.slice(start,end)){
      const btn=action('',()=>select(v,'.wm-row'),'wm-row'),name=changeLabelFor(scope,v.address);
      btn.dataset.kind=style(v);
      btn.setAttribute('aria-label',v.address+' · '+rangeReviewLabel(v));
      btn.setAttribute('aria-pressed',String(v===row));
      const label=element('span','wm-label');
      label.append(element('b','',name===v.address?rangeChangeLabels[v.kind]:name),
        element('small','',name===v.address?(v.newError?'New error':v.clearedError?'Error cleared':v.passed?'Passed':'Review'):
          rangeReviewLabel(v)+(v.passed?' · Passed':'')));
      const {pair,delta}=display(v);
      const numbers=element('span','wm-values');
      numbers.append(element('span','',pair));
      if(delta){const sign=element('b','',delta);sign.dataset.sign=Math.sign(v.difference);numbers.append(sign)}
      btn.append(element('code','',short(v)),label,numbers);btn.title=v.address+' · '+rangeReviewLabel(v)+' · '+pair;
      list.append(btn);
    }
    const card=element('div','wm-items');card.append(list);
    if(items.length>size){
      const back=action('Previous',()=>select(items[start-size],'.wm-row'),'outline','ArrowLeft');
      const more=action('Next',()=>select(items[end],'.wm-row'),'outline','ArrowRight');
      back.disabled=start===0;more.disabled=end===items.length;
      const pages=group(back,element('small','',start+1+'–'+end+' of '+items.length),more);pages.classList.add('wm-pages');
      card.append(pages);
    }
    work.append(map,card);
    const info=element('div','wm-selection');
    info.append(group(jump(row.address),element('b','',rangeReviewLabel(row))));
    const exact=rangeLiteral(row,false)+' → '+rangeLiteral(row,true);
    const change=row.difference!=null?' · Difference '+row.difference:'';
    info.append(element('small','',exact+change));
    detail.append(info);
    if(row.numeric||changeCalendarAddress(row))detail.append(run('Explain '+short(row),()=>{
      guard();draft.changedResult={address:row.address,baselineFile,fromRange:true,calendar:changeCalendarAddress(row),revised:row.formulaChanged,requireSaved:data.requireSaved};
      mode('changes');
    },'primary','ChartColumn'));
    status.textContent='Change '+(pos+1)+' of '+items.length+' · '+data.newErrors+' new errors · '+data.clearedErrors+' cleared';
  }
  paint();
}
