"use strict";
// SpreadsheetML uses an empty <f> node at the top left of the result
// rectangle. r1 is the row input only for horizontal and two-input tables.
function readDataTable(s,node,x,y,warnings){
  try{
    const [l,t,r,d]=rangeOf(attr(node,'ref'));
    if(l!==x||t!==y||flag(node,'del1')||flag(node,'del2'))throw Error();
    const both=flag(node,'dt2D'),across=both||flag(node,'dtr'),v=whatIfAddress(attr(node,'r1'));
    const entry={range:[l-1,t-1,r,d],row:across?v:'',column:both?whatIfAddress(attr(node,'r2')):across?'':v};
    checkWhatIf(entry);
    if(s.whatIf?.some(p=>overlap(whatIfBody(p),entry.range)||overlap(whatIfBody(entry),p.range)))throw Error();
    (s.whatIf??=[]).push(entry);
    return entry;
  }catch{
    warnings.add('a data table with invalid bounds or missing input cells');
    return null;
  }
}
function writeDataTable(c,entry){
  const {row,column}=entry;
  xmlChild(c,'f',{t:'dataTable',ref:selectionAddress(whatIfBody(entry)),dt2D:row&&column?1:0,
    dtr:row?1:0,r1:row||column,r2:row&&column?column:null,ca:1});
}
function scenarioLiteral(value){
  // A scenario holds a constant, even if the string starts with "=".
  if(/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?%?$/i.test(value)||/^(true|false)$/i.test(value))return value;
  if(value.startsWith("'"))return value;
  return excelLiteral(value);
}
function readScenarios(s,xml,warnings){
  const root=firstTag(xml,'scenarios');
  if(!root)return;
  const list=[],seen=new Set();
  for(const [i,src] of childrenNamed(root,'scenario').entries()){
    try{
      const name=readExcelString(attr(src,'name')),comment=readExcelString(attr(src,'comment'));
      const inputs=childrenNamed(src,'inputCells').map(cell=>{
        if(flag(cell,'deleted')||flag(cell,'undone'))throw Error();
        const address=whatIfAddress(attr(cell,'r')),value=scenarioLiteral(readExcelString(attr(cell,'val')));
        return {address,value};
      });
      const scenario={name,comment,inputs,locked:flag(src,'locked'),hidden:flag(src,'hidden')};
      checkScenario(scenario,seen);
      if(+attr(root,'current')===i)s.scenarioIndex=list.length;
      if(+attr(root,'show')===i)s.scenarioShown=list.length;
      list.push(scenario);
    }catch{warnings.add('an invalid or unsupported saved scenario')}
  }
  if(!list.length)return;
  s.scenarios=list;
  if(attr(root,'sqref'))try{
    s.scenarioResults=scenarioAddresses(attr(root,'sqref').trim().split(/\s+/).join(','),false);
  }catch{warnings.add('the scenario summary selection')}
}
function writeScenarios({s,xml,styles}){
  if(!s.scenarios?.length)return;
  const root=sheetTag(xml,'scenarios',{current:s.scenarioIndex,show:s.scenarioShown,sqref:s.scenarioResults?.join(' ')||null});
  for(const {name,comment,locked,hidden,inputs} of s.scenarios){
    const node=xmlChild(root,'scenario',{name:escapeExcelText(name),comment:comment?escapeExcelText(comment):null,
      locked:locked?1:0,hidden:hidden?1:0,count:inputs.length});
    for(const {address,value} of inputs){
      const fmt=decimalFormat(s.styles[address]||EMPTY_STYLE);
      xmlChild(node,'inputCells',{r:address,val:escapeExcelText(value),numFmtId:fmt?styles.numberFormat(fmt):null});
    }
  }
}
