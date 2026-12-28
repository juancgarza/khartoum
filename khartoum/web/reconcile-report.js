'use strict';
function reconciliationSourceValue(raw){
  if(!raw)return '';
  if(raw.startsWith('n'))return +raw.slice(1);
  if(raw.startsWith('b'))return raw==='b1';
  if(raw.startsWith('e'))return raw.slice(1);
  return transformText(raw);
}
function reconciliationReport(data,include){
  const {summary:s,groups}=data;
  const left=data.left.plan,right=data.right.plan,money=!!left.amount;
  const scope=s.passed+' of '+s.checked+' groups matched    /    '+s.failed+' to review    /    '+
    s.rows+' source rows    /    '+s.omittedRows+' omitted';
  const note=include?'Key values and amounts included. This snapshot contains no source formulas.':
    'Source names and addresses included. Key values, amounts and formulas omitted.';
  const meta={prefix:'Reconcile',scope,note};
  const settings=[
    ['Left',s.left.source,s.left.rows,'Included rows'],['Right',s.right.source,s.right.rows,'Included rows'],
    ...s.left.keys.map((v,j)=>['Key '+(j+1),v,s.right.keys[j],'Left and right headings']),
    ['Amount',s.left.amount||'None',s.right.amount||'None','Left and right headings'],
    ['Text',s.text,'',({exact:'Exact text',fold:'Ignore case',clean:'Ignore case and trim outer spaces'})[s.text]],
    ['Repeated keys',s.duplicates,s.repeated,'Groups with multiple rows on either side'],
    ...(money?[['Line rounding',s.decimals==null?'Off':s.decimals,'','Decimal places before summing'],
      ['Tolerance',s.tolerance,'','Inclusive absolute difference']]:[]),
    ...Object.entries(s.statusCounts).map(([key,n])=>['Status',reconciliationStatuses[key],n,'Groups'])
  ];
  const setup={name:'Review',title:'Reconciliation',caption:'Each group has one status. Use its number to find the corresponding source rows.',
    columns:['Setting','Left or option','Right or count','Notes'],widths:[168,253,216,430],
    count:settings.length,rows:function*(){yield* settings}};
  const samples=include?left.keys.map((_,i)=>'Key '+(i+1)+' example'):[];
  const groupList={name:'Groups',title:'Reconciliation by key',
    caption:money?'Left minus right compares totals. Missing or invalid amounts leave the difference blank.':'Matching uses the selected key columns only.',
    columns:['Group','Status','Left rows','Right rows','Left example','Right example',...(money&&include?['Left total','Right total','Difference']:[]),...samples],
    widths:[79,162,92,106,228,228,...(money&&include?[128,128,120]:[]),...samples.map(()=>156)],count:groups.length,
    rows:function*(){
      for(const [i,g] of groups.entries()){
        const item=reconciliationItem(data,i,include);
        const side=g.left.length?'left':'right',frame=data[side].plan.frame;
        const offset=(g[side][0]-1)*frame.columns.length;
        yield [i+1,reconciliationStatuses[g.status],g.left.length,g.right.length,item.left?.address||'',item.right?.address||'',
          ...(money&&include?[item.left?.total??'',item.right?.total??'',item.delta??'']:[]),
          ...samples.map((_,j)=>reconciliationSourceValue(frame.cells[offset+j]))];
      }
    }};
  const extra=include?[...left.keys.map((_,j)=>'Key '+(j+1)),...(money?['Amount']:[])]:[];
  const members={name:'Sources',title:'Source rows',caption:'Addresses refer to the original workbook. Each included source row appears once.',
    columns:['Group','Side','Status','Key cell',...(money?['Amount cell']:[]),'Row issue',...extra],
    widths:[79,86,165,221,...(money?[221]:[]),165,...extra.map(()=>148)],count:s.rows,
    rows:function*(){
      for(const [i,g] of groups.entries())for(const side of ['left','right']){
        const {plan}=data[side],w=plan.frame.columns.length;
        for(const row of g[side]){
          const {key,amount}=reconciliationPoint(data,g,side,row);
          const issue=[...(g.bad_key?['Invalid key '+g.bad_key]:[]),...(reconciliationBadAmount(g,side,row)?['Invalid amount']:[])].join(' / ');
          const raw=include?plan.frame.cells.slice((row-1)*w,row*w):[];
          yield [i+1,side==='left'?'Left':'Right',reconciliationStatuses[g.status],key,...(money?[amount]:[]),issue,
            ...raw.map(reconciliationSourceValue)];
        }
      }
    }};
  return {meta,setup,groupList,members};
}
function reconciliationReportBytes(data,include){
  const {meta,setup,groupList,members}=reconciliationReport(data,include);
  return snapshotTableBytes('Reconciliation',meta,[setup,groupList,members]);
}
function insertReconciliation(data,include){
  const {meta,groupList}=reconciliationReport(data,include);
  const pages=snapshotTablePages(groupList);
  if(book.sheets.length+pages.length>maxSheets)throw Error('Make room for '+pages.length+' report sheets.');
  const initial=book.sheets.length;
  rememberTab();
  change(()=>{
    for(const page of pages){
      const items=[];
      for(let n=0;n<page.count;n++)items.push(page.it.next().value);
      const tab=snapshotTableShell(meta,page,items);
      tab.name=uniqueName('Reconciliation');
      tab.tables[0].name=newTableName('Reconciliation');
      book.sheets.push(tab);
    }
    book.index=initial;
  });
  switchTo(initial);
}
