'use strict';
// Use an isolated Blood calculation for the live preview. Only numeric
// values enter the quote. No inputs from the open workbook are evaluated.
function loanPreview(terms){
  const {price,deposit,rate,months,extra,start}=terms;
  const m=new BloodWorkbook(['Loan']);
  const write=(r,...items)=>items.forEach((item,x)=>m.setUserInput(0,r,x+1,String(item)));
  const read=(r,x)=>{
    const cell=m.getCell(0,r,x);
    if(cell?.type!==1||!Number.isFinite(+cell.text))throw Error('Could not calculate the payment. Check the loan terms.');
    return Number(cell.text);
  };
  write(1,price,deposit,rate/100,months,extra,excelDate(start,false));
  write(2,'=A1-B1','=-PMT(C1/12,D1,A2)','=MIN(A2*(1+C1/12),B2+E1)',
    '=IF(E1=0,D1,MIN(D1,MAX(1,ROUNDUP(ROUND(NPER(C1/12,-B2-E1,A2),8),0))))','=EDATE(F1,D2)');
  const intervals=Math.min(months,24);
  for(let i=0;i<=intervals;i++){
    const r=i+3;
    write(r,Math.round(i*months/intervals),
      '=IF(A'+r+'=0,A2,PV(C1/12,D1-A'+r+',-B2))',
      '=IF(A'+r+'>=D2,0,MAX(0,B'+r+'-FV(C1/12,A'+r+',-E1)))');
  }
  m.evaluate();
  return {principal:read(2,1),payment:read(2,2),first:read(2,3),count:read(2,4),payoff:read(2,5),
    points:seq(intervals+1).map(i=>[read(i+3,1),read(i+3,2),read(i+3,3)])};
}
function loanQuote(host,terms){
  const q=loanPreview(terms);
  const usd=new Intl.NumberFormat('en-US',{style:'currency',currency:'USD'});
  const date=new Intl.DateTimeFormat('en-US',{year:'numeric',month:'short',day:'numeric',timeZone:'UTC'});
  // All supported dates are later than the extra 1900 leap day.
  const paid=date.format(new Date((q.payoff-25569)*86400000));
  const title=element('span','loan-kicker','Scheduled payment');
  const headline=element('strong','loan-payment',usd.format(q.payment));
  const summary=element('dl','loan-totals');
  function stat(label,n){summary.append(element('dt','',label),element('dd','',n))}
  stat('Amount financed',usd.format(q.principal));
  stat('First payment',usd.format(q.first));
  stat('Payments',q.count+' of '+terms.months);
  stat('Paid in full',paid);
  const ns='http://www.w3.org/2000/svg',chart=document.createElementNS(ns,'svg');
  chart.setAttribute('viewBox','0 0 264 107');chart.setAttribute('aria-hidden','true');
  function path(d,cls){
    const line=document.createElementNS(ns,'path');
    line.setAttribute('d',d);line.setAttribute('class',cls);chart.append(line);
  }
  for(let i=0;i<4;i++)path('M3 '+(4+33*i)+'H261','loan-grid');
  for(const series of [1,2]){
    const pts=q.points.map(([p,...values])=>[3+258*p/terms.months,103-99*values[series-1]/q.principal]);
    path('M'+pts.join(' L'),series===1?'loan-normal':'loan-extra');
  }
  const legend=element('div','loan-legend');
  legend.append(element('span','','Scheduled'),element('span','','With extra'));
  host.replaceChildren(title,headline,summary,element('span','loan-kicker','Outstanding balance'),chart,legend);
}
function createLoan(terms,append){
  if(!append){loadBook(loanWorkbook(terms));select(6,4);return}
  if(book.structure?.lockStructure)throw Error('Unprotect the workbook structure or choose New workbook.');
  if(book.sheets.length+4>maxSheets)throw Error('Make room for four worksheets or choose New workbook.');
  const draft=loanWorkbook(terms,book);
  rememberTab();
  change(()=>{
    delete book.selectedSheets;
    book.index=book.sheets.length;
    book.sheets.push(...draft.sheets);
    (book.names??=[]).push(...draft.names);
  });
  switchTo(book.index);select(6,4);
  notice('Added four linked loan sheets · Edit the cells in gold');
}
function loanPlanner(){
  const ui=panel('Loan planner','Add four sheets',()=>createLoan(read(),destination.value==='add'));
  ui.dialog.classList.add('loan-plan');
  const locked=book.structure?.lockStructure||book.sheets.length+4>maxSheets;
  const destination=selectInput('Destination',[['add','Add sheets to this workbook'],['new','New workbook']],locked?'new':'add');
  destination.options[0].disabled=!!locked;
  ui.form.noValidate=true;
  const columns=element('div','loan-columns'),editor=element('div','loan-editor');
  const quote=element('aside','loan-quote');
  quote.setAttribute('aria-label','Loan preview');quote.setAttribute('aria-live','polite');quote.setAttribute('aria-atomic','true');
  const controls=new Map();
  function field(key,label,min,max,step='any'){
    const date=key==='start',now=new Date();
    const today=new Date(now.getTime()-now.getTimezoneOffset()*60000).toISOString().slice(0,10);
    const input=textInput(label,date?today:projectorTerms[key],date?'date':'number');
    input.id='loan-'+key;input.min=min;input.max=max;input.required=true;
    if(!date){input.step=step;input.inputMode=step===1?'numeric':'decimal'}
    const row=labelled(label,[input]);row.firstChild.htmlFor=input.id;
    controls.set(key,{input,label});return row;
  }
  editor.append(group(field('price','Price ($)',1,99999999,0.01),field('deposit','Down payment ($)',0,99999999,0.01)),
    group(field('rate','Annual rate (%)',0,100),field('months','Months',1,360,1)),
    group(field('start','Start date','1904-01-01','9969-12-31'),field('extra','Extra per month ($)',0,99999999,0.01)),
    element('h3','','Equipment value'),
    group(field('life','Useful life (years)',1,30,1),field('salvage','Residual value (%)',0,100)),
    labelled('Destination',[destination]));
  const note=element('p','','Monthly payments in USD, due at the end of each period. Add one-time payments on the Payments sheet. Fees, insurance and taxes are excluded.');
  columns.append(editor,quote);
  ui.content.append(columns,note);
  if(locked)ui.content.append(element('p','','A new workbook is required because the structure is protected or there is no room for four sheets.'));
  function read(){
    const terms={};
    for(const [key,{input,label}] of controls){
      const date=key==='start';
      if(!input.validity.valid||!Number.isFinite(input.valueAsNumber)){
        input.setAttribute('aria-invalid','true');
        if(date)throw Error('Choose a start date from 1904 through 9969.');
        if(input.validity.stepMismatch&&input.step==='0.01')throw Error(label+' accepts up to two decimal places.');
        throw Error(label+' must be '+(input.step==='1'?'a whole number ':'')+'between '+input.min+' and '+input.max+'.');
      }
      terms[key]=date?input.value:input.valueAsNumber;
    }
    if(terms.price<=terms.deposit){
      controls.get('deposit').input.setAttribute('aria-invalid','true');
      throw Error('Down payment must be less than the price.');
    }
    return terms;
  }
  function update(){
    for(const {input} of controls.values())input.removeAttribute('aria-invalid');
    ui.ok.textContent=destination.value==='add'?'Add four sheets':'Create workbook';
    ui.message.textContent='';
    try{loanQuote(quote,read());ui.ok.disabled=false}
    catch(e){
      quote.replaceChildren(element('p','','Complete the loan terms to see payments.'));
      ui.message.textContent=e.message;ui.ok.disabled=true;
    }
  }
  editor.oninput=update;
  update();ui.open(controls.get('price').input);
}
