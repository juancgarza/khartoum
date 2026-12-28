"use strict";
// Read only the four known workbooks listed in pack.cjs. Each open gets a
// new copy, independent of the current workbook, its macros and local saves.
const galleryBooks=EXAMPLE_PAYLOADS;
function galleryFile(name){
  return JSON.parse(new TextDecoder().decode(Codec.unzlibSync(fromBase64(galleryBooks[name]))));
}
function exampleChoices(){
  return [
    {title:'Steeplechase',kind:'Solver',icon:'ChartNoAxesCombined',make:steeplechaseWorkbook,cell:'B8',
      question:'How many tickets should we release?',
      metric:['Added margin','C3','$'],series:['Tickets booked each week','B19:H19'],
      steps:['Use Data → Solver → Solve. The gold cells in row 8 set the ticket mix.',
        'Apply the solution, lower the seat limit in G7 to 590 and solve again.']},
    {title:'Grandstand',kind:'PivotTables',icon:'TableProperties',make:grandstandWorkbook,cell:'B2',
      question:'Which branch brings in the most sales?',
      metric:['Total revenue','B3','$'],series:['Austin, Denver and Phoenix',['C3','E3','G3']],
      steps:['Choose Tack in B2 to filter the PivotTable by category.',
        'Double-click an amount in the table to see its orders on a new sheet.']},
    {title:'Paddock',kind:'Forecasting',icon:'ChartLine',make:()=>galleryFile('Paddock'),cell:'H3',
      question:'How many lessons should we plan for?',
      metric:['Next month’s bookings','C52'],series:['Next six months','C52:C57'],
      steps:['Change the confidence level in H3 from 95% to 80%.',
        'Compare the narrower interval on the chart with the estimates in C52:C57.']},
    {title:'Gatehouse',kind:'What-if analysis',icon:'Grid2X2',make:()=>galleryFile('Gatehouse'),cell:'B4',
      question:'What should a riding clinic cost?',
      metric:['Net income','B11','$'],series:['Income for 120 riders at six prices','E8:J8'],
      steps:['Enter 57 in B4 to try a different ticket price. Check net income in B11.',
        'Use Data → What-if analysis → Scenario Manager to compare saved plans.']},
    {title:'Silks',kind:'Sparklines',icon:'ChartArea',make:()=>galleryFile('Silks'),cell:'A3',
      question:'Which horses are improving?',
      metric:['Top score','C3'],series:['Latest scores for all ten horses','C6:C15'],
      steps:['Choose Trail in A3. Each sparkline follows eight practice sessions.',
        'Raise the target in B3 to 90 and check how many horses meet it in E3.']},
    {title:'Tack Room',kind:'Live summaries',icon:'ChartColumn',make:tackRoomWorkbook,cell:'B2',
      question:'Which products pay for their shelf space?',
      metric:['Gross profit','C5','$'],series:['Monthly profit','I19:I24'],
      steps:['Pick a branch in B2 to compare product margins.',
        'Select A9 to see GROUPBY. A18 uses PIVOTBY to compare every branch.']},
    {title:'Formula lab',kind:'Functions',icon:'FlaskConical',make:()=>galleryFile('Formula-lab'),cell:'F7',
      question:'How does SUMPRODUCT calculate a total?',
      metric:['Total order cost','F7','$'],series:['Unit costs for the four items','B2:B5'],
      steps:['Inspect F7 to see how unit costs and quantities are paired.',
        'Change the quantity in C2 to 3 and compare SUM with SUMPRODUCT.']},
    {title:'Stable budget',kind:'Basics',icon:'Table2',make:demo,cell:'D2',
      question:'Will March stay under budget?',
      metric:['March expenses','D10','$'],series:['Monthly expenses, January to June','B10:G10'],
      steps:['Enter 2500 in D2 to raise the boarding charge.',
        'Check the March total in D10 and the amount left in D12.']},
    {title:'Box Office',kind:'Form controls',icon:'TableProperties',make:boxOfficeWorkbook,cell:'B9',
      question:'What will a day at the races cost?',
      metric:['Total due','B2','$'],series:['Admission and extras','H12:H15'],
      steps:['Choose a meeting and stand. Move the slider to six guests for the group rate.',
        'Compare all stands on the Prices tab. Return to Ticket and print the receipt.']},
    {title:'Weekend',kind:'Quick Analysis',icon:'Sigma',make:weekendWorkbook,cell:'B2:E8',
      question:'Who sold the most tickets on Saturday?',
      metric:['Weekend tickets','I2'],series:['Saturday by venue','I4:I7'],
      steps:['Press Alt+= to total the six shows. Check the grand total in E8.',
        'Undo. Select A1:D7 and press Ctrl+Q to build a PivotTable by venue.']},
    {title:'Matinee',kind:'Power Query',icon:'TableColumnsSplit',make:matineeWorkbook,cell:'B5',
      question:'What did parties of four or more spend?',
      metric:['Opening week gross','E5','$'],series:['Tickets from Monday to Sunday','E9:E15'],
      steps:['Change the minimum party size in the gold cell B5 to 4.',
        'Choose Data → Refresh All. The report keeps all seven dates, even on days without sales.']},
    {title:'Projector',kind:'Loan planner',icon:'ChartLine',make:projectorWorkbook,cell:'G5',
      question:'How much interest would an extra payment save?',
      metric:['Interest saved','F8','$'],series:['Payoff comparison in months',['H13','I13']],
      steps:['Change the extra payment in G5 from $100 to $250. Watch the balance drop faster.',
        'Add a one-time payment in column G of Payments. Compare the original loan on Baseline.']},
    {title:'Continuity',kind:'Formula check',icon:'ListChecks',make:continuityWorkbook,cell:'D9:G20',
      question:'Why is the register $360 ahead of the ledger?',
      metric:['Register gap','F5','$'],series:['Reported gross by screening','F9:F20'],
      steps:['Choose Review → Check formula patterns. Select all three exceptions and review the formulas.',
        'Apply the repairs. Check the register gap and the net to the house. Undo to repeat.']},
    {title:'Turnstile',kind:'Reconciliation',icon:'ArrowRightLeft',make:turnstileWorkbook,cell:'H5',
      question:'How can two wrong receipts still balance?',
      metric:['Absolute gaps','H5','$'],series:['Gap by receipt','H9:H18'],
      steps:['Choose Review → Reconcile tables. Match columns, add Venue to Receipt and compare Gross with Paid.',
        'Group repeated keys. Inspect the two differences and check the signed ticket counts in column I.']},
    {title:'Encore',kind:'Explain a change',icon:'ChartColumn',make:encoreWorkbook,cell:'E5',
      question:'Why did the theater keep less after selling 20 more seats?',
      metric:['Theater share','E5','$'],series:['Ticket sales, distributor fee and theater share',['A5','C5','E5']],
      steps:['Choose Review → Explain a change. Use earlier Encore, allow formula access and compare.',
        'Select Ticket price. Review restoring it, run checks, apply and undo.']},
    {title:'Intermission',kind:'Trace issues',icon:'ListTree',make:intermissionWorkbook,cell:'E5',
      question:'Can one missing exchange rate explain 13 errors?',
      metric:['Matinee sales','A11','MX$'],series:['Ticket sales in Mexican pesos',['A11','C11','E11']],
      steps:['Choose Review → Trace issues and allow formula access. Follow the paths to E5.',
        'Try the confirmed rate of 18. Run the checks, apply the input, then undo.']},
    {title:'Standby',kind:'Spilled arrays',icon:'Grid2X2',make:standbyWorkbook,cell:'A7',
      question:'Can you seat 18 guests without erasing the original list?',
      metric:['Counter total','G3','$'],series:['Paid parties and seats',['B3','D3']],
      steps:['Choose Audit → Inspect spill on A7. Find three obstructions and choose Move formula.',
        'Preview F7, check that I3 reaches 432, then move and undo.']},
    {title:'Nightfall',kind:'Meet a deadline',icon:'Clock',make:nightfallWorkbook,cell:'E5',
      question:'Can the courier make the deadline without changing a five-day booking?',
      metric:['Hours late','E14'],series:['Planned hours, available hours and hours late',['A14','C14','E14']],
      steps:['Choose Review → Explain a change. Use earlier Nightfall, allow formula access and compare.',
        'Choose Reach a target. Keep At most and C5. Find the one edit and check the deadline.']},
    {title:'Penny',kind:'Rounding',icon:'ListChecks',make:pennyWorkbook,cell:'E9:E11',
      question:'Why do three fees of $0.83 add up to $2.48?',
      metric:['Difference','I5','$',2],series:['Round each fee, round once and recorded total',['B5','D5','H5']],
      steps:['Choose Review → Check rounding. Enter H5 as the recorded total and compare.',
        'Preview a rounded column. Run checks, apply, then undo to restore the one-cent difference.']}
  ];
}
// Build the preview from the same formulas as the workbook. Do not save the
// demo, evaluate user formulas, run a macro or alter the active grid.
function examplePreview(entry){
  const original=book,active=model;
  try{
    const next=validateWorkbook(decodeBook(entry.make()));
    book=next;model=freshModel();
    const [name,address,prefix='',digits=0]=entry.metric,[caption,source]=entry.series;
    const read=([x,y])=>model.getCell(next.index,y+1,x+1)?.text??'';
    const result=read(position(address));
    const value=prefix+(Number.isFinite(+result)?(+result).toLocaleString('en-US',{minimumFractionDigits:digits,maximumFractionDigits:digits}):result);
    const data=[];
    if(typeof source==='string'){
      const [l,t,r,b]=rangeOf(source);
      for(let y=t;y<=b;y++)for(let x=l;x<=r;x++)data.push(+read([x,y]));
    }else for(const ref of source)data.push(+read(position(ref)));
    return {next,value,name,address,caption,data};
  }finally{book=original;model=active}
}
function exampleCard(entry,preview,index,total){
  const card=element('div','example-card');
  const {next,value,name,address,caption,data}=preview;
  const strip=element('div','example-strip');
  strip.append(element('span','',entry.kind),element('span','',String(index+1).padStart(2,'0')+' / '+String(total).padStart(2,'0')));
  const stats=element('div','example-stats'),bars=element('div','example-bars');
  const min=Math.min(0,...data),max=Math.max(0,...data),span=max-min||1;
  bars.style.setProperty('--zero',(-min/span*100)+'%');
  bars.setAttribute('role','img');
  bars.setAttribute('aria-label',caption+' · '+data.map(v=>Math.round(v).toLocaleString('en-US')).join(', '));
  for(const v of data){
    const bar=element('i',v<0?'loss':v===max?'high':'');
    bar.style.height=Math.abs(v)/span*100+'%';
    bar.style.bottom=(Math.min(0,v)-min)/span*100+'%';
    bar.title=String(Math.round(v*100)/100);bars.append(bar);
  }
  const metric=element('div','example-metric');
  metric.append(element('span','',name),element('b','',value),element('code','',sheetPrefix(next.sheets[next.index].name)+address));
  const plot=element('div','example-plot');plot.append(bars,element('span','',caption));
  stats.append(metric,plot);
  const instructions=element('ol','example-steps');
  for(const text of entry.steps)instructions.append(element('li','',text));
  card.append(strip,element('h3','',entry.question),stats,instructions);
  return card;
}
function exampleGallery(){
  const choices=exampleChoices(),previews=new Map();
  let index=0;
  const ui=panel('Example gallery','Open example',()=>{
    const next=previews.get(index)?.next;
    if(!next)throw Error('Choose an example first.');
    loadBook(next);selectRect(rangeOf(choices[index].cell),true);
  });
  ui.dialog.classList.add('examples');
  const list=element('div','example-list'),body=element('div','example-view');
  list.setAttribute('role','tablist');list.setAttribute('aria-label','Examples');
  list.setAttribute('aria-orientation','vertical');body.setAttribute('role','tabpanel');
  body.id='example-view';body.setAttribute('aria-live','polite');
  const picker=selectInput('Example workbook',choices.map((c,i)=>[i,c.title+'   /   '+c.kind]),0);
  picker.className='example-picker';picker.onchange=()=>choose(+picker.value);
  const tabs=choices.map(({title,icon:img},i)=>{
    const tab=action(title,()=>choose(i),'example-tab',img);
    tab.id='example-'+i;tab.setAttribute('role','tab');tab.setAttribute('aria-controls',body.id);
    tab.onkeydown=e=>{
      const to={ArrowDown:i+1,ArrowUp:i-1,Home:0,End:choices.length-1}[e.key];
      if(to===undefined)return;
      e.preventDefault();choose((to+choices.length)%choices.length);tabs[index].focus();
    };
    list.append(tab);return tab;
  });
  function choose(i){
    index=i;picker.value=String(i);
    tabs.forEach((tab,j)=>{tab.setAttribute('aria-selected',String(i===j));tab.tabIndex=i===j?0:-1});
    body.setAttribute('aria-labelledby',tabs[i].id);
    ui.message.textContent='';ui.ok.disabled=true;
    try{
      if(!previews.has(i))previews.set(i,examplePreview(choices[i]));
      body.replaceChildren(exampleCard(choices[i],previews.get(i),i,choices.length));
      ui.ok.disabled=false;
    }catch(error){body.replaceChildren();ui.message.textContent=error.message}
  }
  ui.footer.prepend(element('small','example-note','Opens a copy. Undo returns to your workbook.'));
  ui.content.append(list,picker,body);choose(0);
  ui.open(matchMedia('(max-width:680px)').matches?picker:tabs[0]);
}
