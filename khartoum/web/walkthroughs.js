"use strict";
// Only built-in examples can be opened by a link. A URL cannot supply a
// file, formula, selection, permission, command, provider or plan.
const workbookGuides=[
  {id:'investigate',group:'Trace',name:'Intermission',title:'Find the missing exchange rate',
    detail:'Find one input behind 13 errors. Check it against the cashier’s receipt.',
    make:intermissionWorkbook,cell:'Statement!E5',open:()=>agentWorkbench('investigate',{investigationTour:true})},
  {id:'precision',group:'Fix',name:'Penny',title:'Explain a one-cent difference',
    detail:'Compare full precision with the values printed on the tickets.',
    make:pennyWorkbook,cell:'Tickets!D5',table:'Charges',open:()=>calculationPanel(true)},
  {id:'spills',group:'Fix',name:'Standby',title:'Make room for 18 guests',
    detail:'Inspect three cells blocking the list. Keep the ticket stubs intact.',
    make:standbyWorkbook,cell:'Standby!A7',open:inspectSpill},
  {id:'ask',group:'Trace',name:'Matinee',title:'Ask about a receipt',
    detail:'Check a ticket sale, then ask a follow-up about the same order.',
    make:matineeWorkbook,cell:'Orders!E3',table:'BoxOffice',open:()=>agentWorkbench('questions',{receiptGuide:true})},
  {id:'nightfall',group:'Fix',name:'Nightfall',title:'Get the delivery there on time',
    detail:'Work back from a deadline and test a change to the schedule.',
    make:nightfallWorkbook,cell:'Dispatch!E5',open:()=>agentWorkbench('changes',{nightfall:true})},
  {id:'encore',group:'Compare',name:'Encore',title:'Where did $120 go?',
    detail:'Compare two statements and see why selling more seats earned less.',
    make:encoreWorkbook,cell:'Settlement!E5',open:()=>agentWorkbench('changes',{encore:true})},
  {id:'range',group:'Compare',name:'Encore',title:'Compare a block of cells',
    detail:'Check the two settlements side by side and follow a changed result.',
    make:encoreWorkbook,cell:'Settlement!A5:E8',open:()=>agentWorkbench('rangeCompare',{rangeTour:true})},
  {id:'changes',group:'Compare',name:'Matinee-Revised',title:'Match orders across versions',
    detail:'Find changes by receipt number even when the rows moved.',
    make:()=>galleryFile('Matinee-Revised'),cell:'Orders!E22',table:'BoxOffice',
    open:()=>agentWorkbench('versions',{versionBefore:comparisonBook('Original Matinee',matineeWorkbook())})},
  {id:'target',group:'Fix',name:'Encore',title:'Reach a target with fewer edits',
    detail:'Try different inputs, then review what else would change.',
    make:encoreWorkbook,cell:'Settlement!E5',open:()=>agentWorkbench('changes',{encore:true,targetTour:true})},
  {id:'history',group:'Compare',name:'Encore-Earlier',title:'Replay the box office edits',
    detail:'Follow the changes in order and inspect the earlier values.',
    make:()=>encoreWorkbook(true),cell:'Settlement!E5',open:()=>showChanges({example:true})},
  {id:'issues',group:'Trace',name:'Intermission',title:'Trace a calculation error',
    detail:'Follow four paths through the settlement to the same input.',
    make:intermissionWorkbook,cell:'Statement!E5',open:()=>agentWorkbench('issues',{issueTour:true})},
  {id:'rounding',group:'Fix',name:'Penny',title:'Reconcile the ticket fees',
    detail:'Compare rounding each sale with rounding the daily total.',
    make:pennyWorkbook,cell:'Tickets!E9:E11',table:'Charges',
    open:()=>agentWorkbench('rounding',{rounding:{table:'Charges',field:'Fee',range:'E9:E11',target:'H5',places:'2',basis:'both'}})},
  {id:'sources',group:'Trace',name:'Marquee',title:'Check two missing files',
    detail:'Inspect the saved values behind a $2,924 theater share.',
    make:()=>fromExcel(fromBase64(galleryBooks['Marquee.xlsx']),'Marquee',true),cell:'Settlement!E5',
    open:()=>{checkImportedResults();agentWorkbench('sources',{marquee:true})}}
];
const guideLinks=!originalSnapshot&&!vaultOrigin&&typeof location!=='undefined'&&/^https?:$/.test(location.protocol);
function linkedGuide(){
  if(!guideLinks)return;
  const ids=new URLSearchParams(location.search).getAll('try');
  if(ids.length===1)return workbookGuides.find(item=>item.id===ids[0]);
}
const currentGuide=linkedGuide();
function embeddedGuide(){
  if(!originalSnapshot)return;
  const intro=document.getElementById('kh-program');
  return workbookGuides.find(item=>intro?.hasAttribute('data-'+item.id+'-tour'));
}
function launchGuide(guide){
  if(!guide||guide.name!==book.name||guide.table&&!tableByName(guide.table)||
    guide.id==='sources'&&!workbookSnapshots.has(book))return;
  goTo(guide.cell);
  guide.open();
}
function guideLink(id,className,text){
  const link=element('a',className,text),url=new URL(location.href);
  url.search='';url.hash='';
  if(id)url.searchParams.set('try',id);
  link.href=url.href;link.target='_blank';link.rel='noopener noreferrer';
  return link;
}
function guidedExamples(){
  const ui=panel('Guided examples','');
  ui.dialog.classList.add('walkthroughs');
  const list=element('div','guide-cards'),filters=element('div','guide-filters');
  filters.setAttribute('role','group');filters.setAttribute('aria-label','Show examples by task');
  const close=ui.footer.lastChild;
  close.textContent='Close';close.title='Close examples';close.setAttribute('aria-label',close.title);
  ui.content.append(element('p','guide-hint',guideLinks?
    'Each example opens in its own tab with separate local saves. Your main worksheet stays as it is.':
    'Each example opens as a new workbook on this device. Undo returns to your previous workbook.'),filters,list);
  function fresh(guide){
    try{
      loadBook(guide.make());
      ui.dialog.close();
      launchGuide(guide);
    }catch(error){ui.message.textContent=error.message}
  }
  if(currentGuide){
    ui.footer.prepend(guideLink('','guide-home','Main worksheet ↗'));
    ui.content.prepend(action('Restart '+currentGuide.name+' in a new copy',()=>fresh(currentGuide),'guide-restart','RotateCcw'));
  }
  for(const guide of workbookGuides){
    const item=guideLinks?guideLink(guide.id,'guide-option'):action('',()=>fresh(guide),'guide-option');
    item.setAttribute('aria-label',guide.title+' · '+guide.name+(guideLinks?' · Open in a new tab':''));
    const label=element('span','guide-label',guide.name.replace('-',' '));
    item.dataset.guide=guide.id;
    if(guide===currentGuide)item.setAttribute('aria-current','page');
    if(guideLinks)label.append(' ↗');
    item.append(label,element('strong','',guide.title),element('span','guide-detail',guide.detail));
    list.append(item);
  }
  for(const group of ['All',...new Set(workbookGuides.map(g=>g.group))]){
    const includes=g=>group==='All'||group===g.group;
    const filter=action(group+' '+workbookGuides.filter(includes).length,()=>{
      for(const button of filters.children)button.setAttribute('aria-pressed',String(button===filter));
      workbookGuides.forEach((g,i)=>{list.children[i].hidden=!includes(g)});
      list.scrollTop=0;
    });
    filter.setAttribute('aria-pressed',String(group==='All'));
    filters.append(filter);
  }
  ui.open(filters.firstChild);
}
function guideBadge(){
  if(!currentGuide)return;
  const badge=action('Guide',guidedExamples,'guide-badge','BookOpen');
  badge.title='Guided examples · Restart or return to your main worksheet';
  badge.setAttribute('aria-label','Guided examples');
  $('saved').after(badge);
}
