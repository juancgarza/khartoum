// A separate, untimed Excel 365 compatibility check. Never distribute the
// source spreadsheets, their formulas or their cell data with the report.
'use strict';
const assert=require('node:assert/strict');
const path=require('node:path');
const {root,download,runExamples}=require('./excel-examples.cjs');
const folder=path.resolve(process.env.SUMMARY_FILES||path.join(root,'benchmarks/.out/summaries'));
const examples=[
  ['groupby','a3b0a864e934164d93558f80c1b4ff62bf41360d9f3c3b2452175f6ba09e9f9e',10],
  ['pivotby','371a9a48144e99a8146e9d323aefaf30b8ac2571d20cb687cefef9178ab56fbb',14],
  ['excel-groupby-examples','6e7aa104ac16979794f0bd0ee80811c97ce19fd7346ae330c288a4995bc4c6d7',15],
  ['excel-pivotby-examples','12353e5a4fb64bf5393a9febf832445587a611ec8176cb16930b867770fa6c94',21],
  ['excel-groupby-pivotby-lambda','cf73930fa456e2d6e55011f564a7c9aeb88842cf4a361516b33c0fd01dfd1563',7]
];
async function get(name){
  return download(name.startsWith('excel-')?'https://cdn.ablebits.com/excel-tutorials-examples/'+name+'.xlsx':
    'https://exceljet.net/functions/'+name+'-function/workbooks/exceljet_'+name+'_function.xlsx');
}
function checkWorkbook({encoded,verbose}){
  const files=unpackWorkbook(fromBase64(encoded));
  const wb=xmlPart(files,'xl/workbook.xml'),rels=relationships(files,'xl/workbook.xml');
  const strings=descendants(xmlPart(files,'xl/sharedStrings.xml',false),'si').map(sharedText);
  const cases=[];
  for(const [i,sheet] of descendants(wb,'sheet').entries()){
    const path=rels.get(sheet.getAttributeNS(nsRel,'id')).target;
    const xml=xmlPart(files,path),cells=new Map(descendants(xml,'c').map(c=>[attr(c,'r'),c]));
    for(const [anchor,cell] of cells){
      const f=child(cell,'f');
      if(!f||!/\b(GROUPBY|PIVOTBY)\s*\(/i.test(f.textContent))continue;
      const [l,t,r,d]=rangeOf(attr(f,'ref'));
      if(attr(f,'t')!=='array'||ref(l,t)!==anchor)throw Error('Expected an array formula at '+anchor);
      const expected=[];
      for(let y=t;y<=d;y++)for(let x=l;x<=r;x++){
        const c=cells.get(ref(x,y)),v=child(c,'v');
        if(!v)throw Error('Missing reference value at '+ref(x,y));
        const type=attr(c,'t'),text=v.textContent;
        const value=type==='s'?strings[+text]:type==='b'?text==='1':type==='str'?text:type==='e'?{error:text}:+text;
        expected.push({x,y,value});
        // Remove the answer before the file reaches the importer. Retain
        // only the formula at the anchor, dimensions, and unrelated inputs.
        if(c===cell){c.removeAttribute('t');v.remove()}
        else{if(child(c,'f'))throw Error('Overlapping formulas');c.remove()}
      }
      cases.push({i,anchor,l,t,width:r-l+1,height:d-t+1,expected});
    }
    savePart(files,path,xml);
  }
  loadBook(fromExcel(Codec.zipSync(files,{level:1}),'Summary examples'));
  const same=(a,b)=>typeof a==='number'&&typeof b==='number'
    ?Number.isFinite(a)&&Math.abs(a-b)<=1e-9*Math.max(1,Math.abs(a),Math.abs(b))
    :typeof b==='object'?a?.error===b.error:a===b;
  function compare(){
    const result={spills:cases.length,complete:0,cells:0,matched:0,issues:[]};
    for(const {i,anchor,l,t,width,height,expected} of cases){
      const source=model.getCellContent(i,t+1,l+1);
      if(!source.startsWith('='))throw Error('Missing formula at '+anchor);
      const shape=model.getCellArrayStructure(i,t+1,l+1)?.DynamicAnchor;
      const ok=shape?.[0]===width&&shape?.[1]===height;
      const bad=[];
      for(const {x,y,value} of expected){
        const v=model.getCell(i,y+1,x+1);
        const actual=!v?null:v.type===16?{error:v.text}:v.type===1?+v.text:v.type===4?v.text==='TRUE':v.text;
        if(same(actual,value))result.matched++;
        else if(bad.length<3)bad.push(verbose?[ref(x,y),actual,value]:ref(x,y));
      }
      if(ok&&!bad.length)result.complete++;
      else result.issues.push({sheet:i+1,anchor,shape,expected:[width,height],bad});
      result.cells+=expected.length;
    }
    return result;
  }
  const first=compare();
  const inputs=cases.map(({i,l,t})=>model.getCellContent(i,t+1,l+1));
  loadBook(fromExcel(excelBytes(),'Reopened'));
  const sameSources=cases.every(({i,l,t},j)=>model.getCellContent(i,t+1,l+1)===inputs[j]);
  return {first,second:compare(),sameSources};
}

function verify(name,{first,second,sameSources},spills){
  const stable=sameSources&&JSON.stringify(first)===JSON.stringify(second);
  console.log(name,first.complete+'/'+first.spills,'spills',first.matched+'/'+first.cells,'cells',stable?'stable':'round-trip difference');
  if(first.issues.length)console.log(JSON.stringify(first.issues));
  if(!stable)console.log('Reopened',JSON.stringify(second.issues),'same sources',sameSources);
  assert.equal(first.spills,spills);
  assert.equal(first.complete,spills);
  return {spills,cells:first.cells,matched:first.matched,complete:first.complete,stable};
}
if(require.main===module)runExamples({suite:'summaries',folder,examples,get,check:checkWorkbook,verify})
  .catch(error=>{console.error(error);process.exitCode=1});
module.exports={examples};
