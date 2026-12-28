'use strict';
// Scans are read-only and work without permission to return formula text.
// Anything that can suggest an edit uses a separate tool and a fresh scan.
function agentPatternScan(scope,{range,axis='both'}){
  const {i,range:area}=scope.area(range),[l,t,r,d]=area;
  agentRequire((r-l+1)*(d-t+1)<=50000,'Scan a rectangle of at most 50,000 cells.');
  const scan=formulaPatternGrid(i,area,axis,scope.visible,scope.calc);
  scan.range=quoteSheet(book.sheets[i].name)+'!'+selectionAddress(area);
  return scan;
}
function agentPatternSources(scan,row){
  return row.pairs.map(([first,last])=>[agentAddress(scan.i,...scan.coords(first)),agentAddress(scan.i,...scan.coords(last))]);
}
function agentAuditFormulas(scope,args){
  const scan=agentPatternScan(scope,args);
  const {range,axis,examined,skipped,formulas,matchingPairs,counts}=scan;
  const page=agentPage(scan.findings,args);
  const items=page.items.map(row=>{
    const {i,x,y,kind,conflict}=row,address=agentAddress(i,x,y);
    const pairs=agentPatternSources(scan,row);
    const result={address,kind,pairs,conflict};
    if(scope.formulas){
      const source=scan.raw(row.cell);
      const candidate=repairCandidate(scope,scan,row);
      // Never present a truncated or unsupported suggestion as a repair.
      if(source.startsWith('='))result.source=agentText(source,320);
      if(candidate.reason)result.reason=candidate.reason;
      else result.suggested=candidate.text;
    }
    return result;
  });
  const ok=!page.total&&matchingPairs>0;
  return {range,axis,examined,skipped,formulas,matchingPairs,counts,...page,items,checked:1,failed:ok?0:1,ok,
    note:!formulas?'No visible formulas to compare.':page.total?
      'These are possible exceptions. Check both neighboring formulas and any intentional overrides.':
      !matchingPairs?'No matching neighbors. Choose a range with repeated formulas.':
      'No breaks found between matching neighbors. This does not check formula correctness.'};
}
