'use strict';
const reconciliationModes={
  review:'Review duplicates',group:'Group repeated keys'
};
const reconciliationTextModes={
  exact:'Exact text',fold:'Ignore case',clean:'Ignore case and trim edges'
};
function initialReconciliation(scope){
  const tables=[];
  for(const i of scope.tabs())for(const t of book.sheets[i].tables||[])
    tables.push([t.name,t.name+' · '+book.sheets[i].name]);
  const single=a.x===b.x&&a.y===b.y,t=tableAt();
  const selected=t&&(single||t.range.every((v,j)=>rect()[j]===v));
  const range=quoteSheet(current().name)+'!'+selectionAddress(single?regionAround():rect());
  const left=selected?t.name:single&&tables.length?tables[0][0]:'';
  return {tables,left:{table:left,range},right:{table:tables.find(([v])=>v!==left)?.[0]||'',range:''},visibleOnly:false};
}
function reconciliationSpec(value){
  if(value.table)return {table:value.table};
  const text=value.range.trim();
  agentRequire(!!text,'Choose two sources. Include the column headings in each range.');
  return {range:text.includes('!')?text:quoteSheet(current().name)+'!'+text};
}
function agentReconcilePanel(context){
  const {session,scope,view,draft,run,mode,note,subtitle,bottom,message}=context;
  const state=draft.reconciliation??=initialReconciliation(scope),origin=book,original=model;
  const sides=['left','right'],label=s=>s==='left'?'Left':'Right';
  function currentBook(){
    agentRequire(book===origin&&model===original,'The workbook changed. Start a new comparison.');
  }
  function draw(title,...content){
    message.textContent='';view.scrollTop=0;
    view.replaceChildren(subtitle(title),...content);
  }
  function sources(){
    const fields=element('div','rc-sources');
    for(const side of sides){
      const s=state[side],name=label(side),card=element('div','rc-source');
      const select=selectInput(name+' source',[['','Worksheet range'],...state.tables],s.table);
      const input=textInput(name+' range',s.range);input.spellcheck=false;input.placeholder='Sales!A1:D100';
      const range=agentField('Range with headings',input);
      const update=()=>{s.table=select.value;range.hidden=!!s.table};
      select.onchange=update;input.oninput=()=>{s.range=input.value};update();
      card.append(agentField(name+' source',select),range);fields.append(card);
    }
    const visibility=checkBox('Visible rows only',state.visibleOnly);
    visibility.el.onchange=()=>{state.visibleOnly=visibility.el.checked};
    const permissions=element('div','rc-scope');
    permissions.append(visibility.row,element('small','aw-hint','Hidden or filtered rows stop the comparison unless you allow them to be skipped.'));
    draw('Reconcile tables',note('Choose a table or enter a range from each list. Match keys in any column order, then compare totals if needed.'),fields,permissions);
    const next=run('Match columns',()=>{
      currentBook();
      const sources=sides.map(key=>reconciliationSpec(state[key]));
      const data=sources.map(spec=>agentTableSource(scope,{...spec,visibleOnly:state.visibleOnly}));
      agentRequire(data.every(d=>d.rows.length),'Choose at least one visible row on both sides.');
      const signature=JSON.stringify([sources,state.visibleOnly]);
      if(signature!==state.signature){state.signature=signature;state.options=null}
      columns(sources,data);
    },'primary','ArrowRight');
    bottom('The source sheets stay unchanged.',action('Recipes',()=>mode('recipes'),'outline','ListRestart'),next);
    fields.onkeydown=e=>{if(e.key==='Enter'&&e.target.matches('input')){e.preventDefault();next.click()}};
  }
  function columns(specs,data){
    const [l,r]=data.map(v=>v.input.columns);
    const key=v=>v.toUpperCase().normalize('NFC').trim();
    const common=l.filter(v=>r.some(u=>key(u)===key(v)));
    const firstKey=common.find(v=>/(^|\s)(id|ref|code|reference|order|ticket|receipt|folio|clave)(\s|$)/i.test(v))||common[0]||l[0];
    const defaultRight=r.find(x=>key(x)===key(firstKey))||r[0];
    const opts=state.options??={pairs:[[firstKey,defaultRight]],text:'exact',duplicates:'review',money:false,amounts:[],
      decimals:'',tolerance:'0'};
    const head=element('div','rc-sources');
    for(const [i,d] of data.entries()){
      const item=element('div','rc-end');
      item.append(element('strong','',label(sides[i])+' · '+d.input.title),
        element('span','aw-hint',auditNumber(d.rows.length)+' rows · '+d.input.columns.length+' fields'+
          (d.input.hidden?' · '+auditNumber(d.input.hidden)+' skipped':'')));
      head.append(item);
    }
    const pairs=element('div','rc-pairs');
    const available=i=>[l,r][i].filter(v=>!opts.pairs.some(pair=>pair[i]===v));
    const add=action('Add key',()=>{
      const left=available(0)[0],right=available(1);
      opts.pairs.push([left,right.find(v=>key(v)===key(left))||right[0]]);
      paint();pairs.querySelectorAll('select')[opts.pairs.length*2-2]?.focus();
    },'outline','Plus');
    const amountToggle=checkBox('Compare amounts',opts.money),money=element('div','rc-money');
    const factor=selectInput('Round each amount',[['','Keep full precision'],...seq(7).map(n=>[n,n+' decimal '+(n===1?'place':'places')])],opts.decimals);
    const tolerance=textInput('Absolute tolerance',opts.tolerance);
    tolerance.inputMode='decimal';
    factor.onchange=()=>{opts.decimals=factor.value};
    tolerance.oninput=()=>{opts.tolerance=tolerance.value};
    const amounts=element('div','rc-pair');
    money.append(amounts,group(agentField('Round each amount',factor),agentField('Absolute tolerance',tolerance)),
      element('small','aw-hint','Round each line before summing. Differences at or below the tolerance count as matches.'));
    function updateAmounts(){
      const fields=[available(0),available(1)];
      const disabled=fields.some(names=>!names.length);
      amountToggle.el.disabled=disabled;
      if(disabled)opts.money=amountToggle.el.checked=false;
      money.hidden=!opts.money;
      if(!opts.money)return;
      amounts.replaceChildren();
      for(const [i,names] of fields.entries()){
        if(!names.includes(opts.amounts[i]))opts.amounts[i]=names.find(v=>/^(amount|paid|gross|price|total|payment|importe|monto|due|deposit)$/i.test(v))||names[0];
        const name=label(sides[i])+' amount',select=selectInput(name,names,opts.amounts[i]);
        select.onchange=()=>{opts.amounts[i]=select.value};
        amounts.append(agentField(name,select));
      }
    }
    function paint(){
      pairs.replaceChildren();
      for(const [j,pair] of opts.pairs.entries()){
        const row=element('div','rc-pair');
        for(const [i,names] of [l,r].entries()){
          const name=label(sides[i])+' key '+(j+1),field=selectInput(name,names,pair[i]);
          field.onchange=()=>{pair[i]=field.value;updateAmounts()};
          row.append(agentField(name,field));
        }
        const remove=button('Remove key '+(j+1),'X',()=>{opts.pairs.splice(j,1);paint();add.focus()});
        remove.className='outline';remove.type='button';
        remove.classList.add('rc-remove');remove.disabled=opts.pairs.length===1;
        row.append(remove);pairs.append(row);
      }
      add.disabled=opts.pairs.length>=Math.min(l.length,r.length,4);
      updateAmounts();
    }
    amountToggle.el.onchange=()=>{opts.money=amountToggle.el.checked;updateAmounts()};
    paint();
    const text=selectInput('Text matching',Object.entries(reconciliationTextModes),opts.text);
    const duplicates=selectInput('Repeated keys',Object.entries(reconciliationModes),opts.duplicates);
    const hint=element('small','aw-hint');
    const explain=()=>{
      opts.duplicates=duplicates.value;
      hint.textContent=opts.duplicates==='group'?
        'A repeated key counts once. Amounts for all its rows are added on each side.':
        'Each key must appear once on each side. Repeated keys need review even when the totals agree.';
    };
    text.onchange=()=>{opts.text=text.value};duplicates.onchange=explain;explain();
    const settings=element('div','rc-settings');
    settings.append(pairs,group(add,amountToggle.row),money,group(agentField('Text matching',text),agentField('Repeated keys',duplicates)),hint);
    draw('Match columns',head,settings);
    const execute=run('Reconcile',()=>{
      currentBook();
      const spec=i=>({...specs[i],keys:opts.pairs.map(row=>row[i]),...(opts.money?{amount:opts.amounts[i]}:{})});
      const args={left:spec(0),right:spec(1),text:opts.text,duplicates:opts.duplicates,...(state.visibleOnly?{visibleOnly:true}:{})};
      if(opts.money){
        const raw=tolerance.value.trim();
        agentRequire(/^(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(raw)&&Number.isFinite(+raw),'Enter a nonnegative amount for the tolerance.');
        args.tolerance=+raw;
        if(opts.decimals!=='')args.decimals=+opts.decimals;
      }
      const step={tool:'reconcile_tables',args};
      session.recipes.validate({format:session.recipes.format,steps:[step]});
      const result=reconcileSources(scope,args);
      reconcilePanelResults(context,result,step,currentBook,()=>columns(specs,data));
    });
    bottom('Blank and error keys always need review. Text and numeric IDs remain distinct.',
      action('Change sources',sources,'outline','ArrowLeft'),execute);
    pairs.querySelector('select')?.focus();
  }
  sources();
}
