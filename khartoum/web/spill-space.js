'use strict';
// A suggestion is an empty rectangle on the same visible worksheet, never
// a promise about how a formula will calculate at its new origin. The
// human review repeats these tests immediately before preparing each copy.
function spillSite(scope,i,area,empty=true){
  const s=book.sheets[i],[l,t,r,d]=area;
  if(l<0||t<0||r>=maxCols||d>=maxRows||sheetProtected(s)||
    !scope.visibleRange(auditId(i,l,t),auditId(i,r,d)))return false;
  const hits=rect=>overlap(rect,area);
  if(s.merges?.some(hits)||s.tables?.some(o=>hits(o.range))||
    s.validations?.some(v=>hits(v.range))||s.whatIf?.some(o=>hits(o.range))||
    s.workbookSource?.areas?.some(hits)||s.query&&l<s.query.width&&t<s.query.height||
    model.pivots?.[i]?.some(p=>hits(p.range)||p.filterOnly&&hits(pivotPageArea(p))))return false;
  const results=model.results[i].cells;
  for(let row=t;row<=d;row++)for(let col=l;col<=r;col++){
    const key=ref(col,row);
    if(empty&&(s.rows[row]?.[col]||results.has(row*maxCols+col)))return false;
    const style=sheetCellStyle(s,col,row);
    if(style.choices?.length||style.checkbox||style.hideValue||(empty?s.arrayTargets?.[key]:s.arrayTargets?.[key]?.[0])||sparkAt(col,row,s)||
      s.pictures?.[key]||s.runs?.[key]||s.readings?.[key]||s.notes?.[key]!=null||s.threads?.[key]||s.links?.[key])return false;
  }
  return true;
}
function spillSpace(scope,{i,x,y,rows,columns,state,cells}){
  if(!['edge','blocked'].includes(state)||cells>blockLimit||columns>maxCols||rows>maxRows||
    !spillSite(scope,i,[x,y,x,y],false))return null;
  // A gutter makes it easier to distinguish two tables. Try the same row
  // first, then below, then the two other sides. Keep search work bounded
  // even in a packed worksheet. The user can still specify a destination.
  const trials=Math.min(12,Math.floor(1000000/(4*cells)));
  for(let j=1;j<=trials;j++){
    for(const [l,t] of [[x+j*(columns+1),y],[x,y+j*(rows+1)],[x-j*(columns+1),y],[x,y-j*(rows+1)]]){
      const area=[l,t,l+columns-1,t+rows-1];
      if(spillSite(scope,i,area))return area;
    }
  }
  return null;
}
