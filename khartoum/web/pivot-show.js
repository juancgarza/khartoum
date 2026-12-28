"use strict";
// Show Values As works on the ordered members in the report. Substitute
// dimension keys before aggregation. A previous item is the previous visible
// member inside this parent, which need not be the previous source record.
const pivotAs=[
  ['normal','Value'],['percentOfTotal','% of grand total'],['percentOfRow','% of row total'],['percentOfCol','% of column total'],
  ['percent','% of item'],['difference','Difference from'],['percentDiff','% difference from'],
  ['runTotal','Running total in'],['percentOfRunningTotal','% running total in'],
  ['percentOfParentRow','% of parent row'],['percentOfParentCol','% of parent column'],['percentOfParent','% of parent total'],
  ['rankAscending','Rank · smallest first'],['rankDescending','Rank · largest first'],['index','Index']
];
const pivotExtensions=new Set(['percentOfParentRow','percentOfParentCol','percentOfParent','rankAscending','rankDescending','percentOfRunningTotal']);
const pivotNeedsItem=show=>['percent','difference','percentDiff'].includes(show);
const pivotNeedsBase=show=>pivotNeedsItem(show)||['runTotal','percentOfRunningTotal','rankAscending','rankDescending','percentOfParent'].includes(show);
const pivotPercent=show=>show?.startsWith('percent');
const pivotMemberKey=item=>String(item.value).toUpperCase();
function pivotPeers(axis,items,j){
  const result=new Map();
  for(const entry of axis){
    if(entry.measure===-1||entry.items.length<=j)continue;
    let match=true;
    for(let k=0;k<j;k++)if(pivotMemberKey(entry.items[k])!==pivotMemberKey(items[k])){match=false;break}
    if(!match)continue;
    const v=entry.items[j],key=pivotMemberKey(v);
    if(!result.has(key))result.set(key,v);
  }
  return Array.from(result.values());
}
function pivotPresentation(view,m,rows,cols,calculate){
  const show=m.show||'normal';
  const value=calculate(rows,cols);
  const blank='=""',missing=excelString(view.missingCaption||'');
  const ratio=(a,b,empty='0')=>'=IFERROR('+a+'/'+b+','+empty+')';
  if(show==='normal'){
    // A missing cross-product and an observed zero are distinct in Excel.
    if(rows.length&&cols.length&&!m.aggregate.startsWith('COUNT'))
      return '=IF('+calculate(rows,cols,true)+','+value+','+missing+')';
    return '='+value;
  }
  if(show==='percentOfTotal')return ratio(value,calculate([],[]));
  if(show==='percentOfRow')return ratio(value,calculate(rows,[]));
  if(show==='percentOfCol')return ratio(value,calculate([],cols));
  if(show==='percentOfParentRow')return ratio(value,calculate(rows.slice(0,-1),cols),'""');
  if(show==='percentOfParentCol')return ratio(value,calculate(rows,cols.slice(0,-1)),'""');
  if(show==='index')return '=IFERROR('+value+'*'+calculate([],[])+'/('+calculate(rows,[])+'*'+calculate([],cols)+'),0)';
  const field=m.baseField;
  const vertical=view.rowFields.includes(field),j=(vertical?view.rowFields:view.colFields).indexOf(field);
  if(j<0)throw Error('Choose a row or column field for '+m.caption+'.');
  const items=vertical?rows:cols;
  if(items.length<=j)return blank;
  const at=subset=>vertical?calculate(subset,cols):calculate(rows,subset);
  if(show==='percentOfParent')return ratio(value,at(items.slice(0,j+1)),'""');
  const current=pivotMemberKey(items[j]),axis=vertical?view.rows:view.cols;
  const peers=pivotPeers(axis,items,j);
  const i=peers.findIndex(p=>pivotMemberKey(p)===current);
  const replace=peer=>at(items.map((item,k)=>j===k?peer:item));
  if(pivotNeedsItem(show)){
    const base=m.baseItem==='next'?peers[i+1]:m.baseItem==null||m.baseItem==='previous'?peers[i-1]:
      peers.find(p=>pivotMemberKey(p)===pivotMemberKey(m.baseItem));
    if(!base||show!=='percent'&&current===pivotMemberKey(base))return blank;
    const denominator=replace(base);
    if(show==='percent')return ratio(value,denominator,'""');
    if(show==='difference')return '='+value+'-'+denominator;
    const difference='('+value+'-'+denominator+')';
    return '=IF('+calculate(rows,cols,true)+',IFERROR('+difference+'/'+denominator+',""),#NULL!)';
  }
  if(i<0)return blank;
  const rank=show==='rankAscending'||show==='rankDescending';
  const selected=rank?peers:peers.slice(0,i+1);
  if(selected.length>255)throw Error('Use no more than 255 items per ranking or running total.');
  const terms=selected.map(replace).join(',');
  if(rank)return '=RANK.EQ('+value+',HSTACK('+terms+'),'+Number(show==='rankAscending')+')';
  const running='SUM('+terms+')';
  if(show==='runTotal')return '='+running;
  if(show==='percentOfRunningTotal')return ratio(running,at(items.filter((_,k)=>k!==j)),'""');
  throw Error('Unsupported value display for '+m.caption+'.');
}
function pivotNumberFormat(show,format){
  if(pivotPercent(show))return '0.0%';
  if(show==='index')return '0.000';
  if(show?.startsWith('rank'))return '0';
  return format;
}
