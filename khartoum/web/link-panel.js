'use strict';
function worksheetRelationships(){
  if(model.pendingCalculation?.size)throw Error('Recalculate the workbook before checking worksheet links.');
  const network=worksheetNetwork(agentScope()),original=book,baseline=model;
  const {dialog,form,heading,content,message,footer,open}=panel('Worksheet relationships',null);
  dialog.classList.add('worksheet-links');
  form.onsubmit=e=>e.preventDefault();
  heading.after(element('small','wl-book',book.name));
  const scope=selectInput('Focus sheet',[['all','All worksheets'],...network.nodes.map(n=>[n.id,n.name])],'all');
  const direction=selectInput('Link direction',[['both','Both directions'],['precedents','Inputs'],['dependents','Dependents']],'both');
  const levels=selectInput('Link levels',[[1,'1 level'],[2,'2 levels'],[3,'3 levels'],[maxSheets,'All levels']],maxSheets);
  const summary=element('div','wl-summary'),caption=element('p','wl-caption'),tools=element('div','wl-filters');
  summary.setAttribute('role','status');
  const reset=action('Reset',()=>{scope.value='all';direction.value='both';levels.value=String(maxSheets);draw()},'outline');
  tools.append(scope,direction,levels,reset);
  const top=group(summary,element('div','grow'),tools);top.classList.add('wl-top');
  const plot=element('div','wl-plot'),details=element('div','wl-details');
  const sidebar=element('div','wl-links'),references=element('div','wl-examples');
  details.append(sidebar,references);
  const advice=element('small','wl-advice','Only visible formula links. Arrows point to the sheet using each input.');
  const hint=element('small','wl-hint');
  content.append(top,plot,caption,details);
  let layout,view,diagram,active,linkPage=0,refPage=0;
  function live(){
    if(book===original&&model===baseline)return true;
    message.textContent='The workbook changed. Reopen Worksheet relationships.';return false;
  }
  const size=6;
  function pager(parent,title,page,count,change,unit){
    const group=element('div','wl-page');
    const label=element('span','wl-paging',count?(page*size+1)+'–'+Math.min(count,(page+1)*size)+' of '+auditNumber(count):'');
    group.append(element('h3','',title),label);
    if(count>size){
      const back=action('',()=>change(page-1),'outline','ArrowLeft'),next=action('',()=>change(page+1),'outline','ArrowRight');
      back.title='Previous '+unit;next.title='Next '+unit;
      for(const btn of [back,next])btn.setAttribute('aria-label',btn.title);
      back.disabled=!page;next.disabled=(page+1)*size>=count;
      group.append(back,next);
    }
    parent.append(group);
  }
  function showReferences(focusButton){
    references.replaceChildren();
    if(!active)return;
    const rows=active.refs;
    pager(references,'Source range  →  Formula cell',refPage,rows.length,page=>{
      const name=page<refPage?'Previous ranges':'Next ranges';
      refPage=page;showReferences(name);
    },'ranges');
    const list=element('div','wl-rows');
    for(const sample of rows.slice(refPage*size,(refPage+1)*size)){
      const {reads,formula}=worksheetExample(sample);
      const visit=text=>{
        const button=action(text,()=>{
          if(!live())return;
          try{goTo(text);dialog.close()}catch(e){message.textContent=e.message}
        },'wl-cell');
        button.title='Go to '+text;return button;
      };
      const row=element('div','wl-example');
      const arrow=element('span','wl-arrow','→');arrow.setAttribute('aria-hidden','true');
      row.append(visit(reads),arrow,visit(formula));list.append(row);
    }
    references.append(list);
    if(focusButton)focusPager(references,focusButton);
  }
  function focusPager(node,title){
    const button=node.querySelector('button[title="'+title+'"]');
    (button&&!button.disabled?button:node.querySelector('button:not(:disabled)'))?.focus();
  }
  function showLinks(focusButton){
    sidebar.replaceChildren();
    pager(sidebar,'Formulas by link',linkPage,view.links.length,page=>{
      const name=page<linkPage?'Previous links':'Next links';
      linkPage=page;selectLink(view.links[page*size]);
      focusPager(sidebar,name);
    },'links');
    const list=element('div','wl-rows');
    for(const link of view.links.slice(linkPage*size,(linkPage+1)*size)){
      const source=layout.nodes[link.from].name,target=layout.nodes[link.to].name;
      const btn=action('',()=>selectLink(link,false,true),'wl-pair');
      btn.title=source+' → '+target+' · '+auditNumber(link.formulas)+' '+(link.formulas===1?'formula':'formulas');
      btn.setAttribute('aria-label',btn.title);btn.setAttribute('aria-pressed',String(link===active));
      btn.append(element('span','',source),element('span','wl-arrow','→'),element('span','',target),
        element('strong','',auditNumber(link.formulas)));
      list.append(btn);
    }
    sidebar.append(list);
    if(focusButton)list.querySelector('[aria-pressed=true]')?.focus({preventScroll:true});
  }
  function selectLink(link,viaArrow=false,keepFocus=false){
    active=link;refPage=0;
    if(viaArrow)linkPage=Math.floor(view.links.indexOf(link)/size);
    diagram.mark(link);showLinks(keepFocus);showReferences();
  }
  function focusOn(id){
    scope.value=scope.value===String(id)?'all':String(id);draw();
    scope.focus({preventScroll:true});
  }
  function draw(){
    const focus=scope.value==='all'?null:+scope.value;
    direction.disabled=levels.disabled=focus===null;
    if(!layout||layout.focus!==focus)layout=worksheetLayout(network,focus);
    view=worksheetSubset(layout,direction.value,+levels.value);
    message.textContent='';summary.replaceChildren();
    for(const [count,label] of [[view.nodes.length,'sheet'],[view.links.length,'link'],[view.formulas,'formula']]){
      const item=element('span');
      item.append(element('strong','',auditNumber(count)),label+(count===1?'':'s'));
      summary.append(item);
    }
    diagram=relationshipDiagram(layout,view.links,selectLink,focusOn);
    plot.replaceChildren(diagram.frame);
    const clipped=diagram.drawn<view.links.length||diagram.cards<view.nodes.length;
    const mutual=view.nodes.some(n=>n.members>1);
    hint.textContent=network.partial?'Partial map. Some references exceeded the analysis limits.':
      clipped?'Showing '+diagram.cards+' sheets and '+diagram.drawn+' links in the diagram. Focus to see more.':
      mutual?'⇄   Mutual links between sheets can use independent cells.':'Select an arrow to inspect it. Select a sheet to focus the map.';
    if(!network.partial&&!clipped&&mutual&&focus===null)hint.title='Two or more worksheets refer to each other. This alone is not a formula cycle.';
    else hint.title='';
    caption.replaceChildren(advice,hint);
    details.hidden=!view.links.length;
    linkPage=0;
    if(!view.links.length){
      const empty=element('div','wl-empty');
      empty.append(element('strong','','No cross-sheet formula links in this view'),
        element('p','',focus===null?'Formulas on one worksheet, external files and refresh operations are outside this map.':
          'Try both directions or choose All worksheets.'));
      plot.append(empty);
    }else selectLink(view.links[0]);
    exportButton.disabled=view.links.length>10000;
    exportButton.title=exportButton.disabled?'Focus on one worksheet to reduce the number of links.':'Save the current view and worksheet inventory';
    requestAnimationFrame(()=>dialog.open&&diagram.center());
  }
  direction.onchange=levels.onchange=scope.onchange=draw;
  const exportButton=action('Excel report',()=>{
    if(!live())return;
    try{download('Worksheet relationships.xlsx',relationshipBytes(layout,view),officeMime(false))}
    catch(error){message.textContent=error.message}
  },'outline','FileSpreadsheet');
  const save=action('Save recipe',()=>{
    if(!live())return;
    const args=layout.focus===null?{}:{sheet:layout.nodes[layout.focus].name,direction:view.direction,depth:view.depth};
    const recipe={format:'khartoum.recipe/v1',steps:[{tool:'worksheet_links',args}]};
    download('Relationships.khrecipe.json',JSON.stringify(recipe,null,2)+'\n','application/json');
  },'outline','FileDown');
  footer.replaceChildren(element('small','wl-help','Select a range or formula cell to open it in the worksheet.'),
    element('div','grow'),save,exportButton,action('Done',()=>dialog.close(),'primary'));
  draw();open(scope);
  const viewport=matchMedia('(max-width:670px)');
  const resize=()=>{if(dialog.open&&viewport.matches!==diagram.compact)draw()};
  viewport.addEventListener('change',resize);
  dialog.addEventListener('close',()=>viewport.removeEventListener('change',resize),{once:true});
}
