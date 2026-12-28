// Verify native Excel sparkline groups against the source OOXML, then
// compare styles, addresses, point values and shapes after re-export.
'use strict';
const path=require('node:path'),assert=require('node:assert/strict');
const {root,download,runExamples}=require('./excel-examples.cjs');
const folder=path.resolve(process.env.SPARK_FILES||path.join(root,'benchmarks/.out/sparks'));
const examples=[
  ['demy0','86b18ec6545406789cd159eae0f2f9530d24163a5a62838653ef0b49969c4729',3,3],
  ['insider0','2e6b56376dfeb00c868a2bd0fea3977ae4e0e3a67c185d244f201f5e0492d66d',28,11],
  ['hub0','3d4a479c87f7260dc00dcd44b7c4ba2d92683aec5863c0a74b9763304adcb7dd',33,4]
];
const get=name=>download({
  demy0:'https://www.exceldemy.com/wp-content/uploads/2022/07/Use-Sparklines.xlsx',
  insider0:'https://media.excelinsider.com/uploads/2025/08/How-to-Create-Sparklines-in-Excel-1.xlsx',
  hub0:'https://d13ot9o61jdzpp.cloudfront.net/files/excel_sparklines.xlsx'
}[name]);
function check({encoded,verbose}){
  const input=fromBase64(encoded),files=unpackWorkbook(input);
  const wb=xmlPart(files,'xl/workbook.xml'),rels=relationships(files,'xl/workbook.xml'),cases=[];
  for(const [i,tab] of descendants(wb,'sheet').entries()){
    const xml=xmlPart(files,rels.get(tab.getAttributeNS(nsRel,'id')).target);
    for(const [j,group] of descendants(xml,'sparklineGroup').entries()){
      for(const el of descendants(group,'sparkline')){
        cases.push({i,j,kind:group.getAttribute('type')||'line',
          cell:child(el,'sqref').textContent,source:child(el,'f').textContent});
      }
    }
  }
  const test=bytes=>{
    loadBook(fromExcel(bytes,'Sparklines'));
    const shapes=[],issues=[];
    let hits=0;
    for(const {i,j,kind,cell,source} of cases){
      if(book.index!==i)switchTo(i);
      const g=current().sparklines?.[j],item=g?.series.find(v=>v.address===cell);
      if(!item||g.kind!==kind||item.data!==source){issues.push(cell);continue}
      const data=sparkStats(g).series.get(item),svg=sparkSVG(g,item),paths=[...svg.querySelectorAll('path')];
      if(!data.pts.length||!paths.length||paths.some(p=>!p.getAttribute('d')||/NaN|Infinity/.test(p.getAttribute('d'))))issues.push(cell);
      else hits++;
      shapes.push([data.pts,svg.innerHTML]);
    }
    const groups=book.sheets.flatMap(s=>s.sparklines||[]);
    return {hits,groups:groups.length,issues,signature:JSON.stringify({groups,shapes})};
  };
  const a=test(input),b=test(excelBytes());
  return {cases:cases.length,groups:a.groups,matched:a.hits,reopened:b.hits,
    stable:a.signature===b.signature&&a.hits===b.hits,issues:verbose?a.issues:[]};
}
function verify(name,{issues,...r},n,groups){
  console.log(name,r.matched+'/'+n,'charts in',r.groups,'groups,',r.reopened,'on reopen',r.stable?'stable':'changed');
  if(issues.length)console.log(issues);
  assert.equal(r.cases,n);assert.equal(r.groups,groups);return r;
}
runExamples({suite:'sparklines',folder,examples,get,check,verify}).catch(err=>{console.error(err);process.exitCode=1});
