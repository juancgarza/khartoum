'use strict';
const path=require('node:path');
const assert=require('node:assert/strict');
const {unzipSync}=require('../../khartoum/web/node_modules/fflate');
const {root,sha,download,runExamples,checkCells,verifyCells}=require('./excel-examples.cjs');
const folder=path.resolve(process.env.WHATIF_FILES||path.join(root,'benchmarks/.out/whatif'));
const examples=[
  ['able','39504fd153352db127ab4c86535cb3a71932838cc5db7f7d164d65c967dfcbe6',41],
  ['demy','d20b2b14712098347b5fbbcf6bfd7707ef95896a928650927d7e36c605b6754a',36]
];
const plans=[
  ['ct','b074d36a2ba47e6c10b89ad0269cc621dd954829cb99186ca281db6015ad70a8',2],
  ['ct0','65d386f9d552dca997022258cd774499209d3ab0bf9256a52198bd8ad4e938b0',2]
];
async function get(name){
  if(name==='able')return download('https://cdn.ablebits.com/excel-tutorials-examples/excel-data-table.xlsx');
  if(name==='demy')return download('https://www.exceldemy.com/wp-content/uploads/2022/08/Creating-One-Variable-Data-Table-Using-What-If-Analysis.xlsx');
  const old=name==='ct0',filename=old?'Scenarios01':'excelscenarios02';
  const zip=await download('https://www.contextures.com/'+(old?'':'exceltipsamples/')+filename+'.zip');
  assert.equal(sha(zip),old?'ca38491219094f4c9ea5f593aa254116815be7c67d36611ec998d9810bd4035b':'7514a92425cd72bdbcec94f38484c577eacc4b7f87086561711f9289c876b966');
  return Buffer.from(unzipSync(zip)[filename+'.xlsx']);
}
function checkPlans({encoded}){
  // Independent check of each of the two departments in both versions.
  // Delete the result cache before each load and replay every set of inputs.
  function test(bytes){
    const files=unpackWorkbook(bytes),wb=xmlPart(files,'xl/workbook.xml'),rels=relationships(files,'xl/workbook.xml');
    for(const [i,tab] of descendants(wb,'sheet').entries()){
      const path=rels.get(tab.getAttributeNS(nsRel,'id')).target,xml=xmlPart(files,path);
      if(!firstTag(xml,'scenarios'))continue;
      const result=descendants(xml,'c').find(c=>attr(c,'r')==='B6');
      child(result,'v')?.remove();savePart(files,path,xml);
      loadBook(fromExcel(Codec.zipSync(files),'Scenario test'));
      book.index=i;
      const s=book.sheets[i],prior=s.scenarioIndex;
      const ok=s.scenarios.map(item=>{
        const test=scenarioTrial(item),sale=test.getCell(i,3,2),cost=test.getCell(i,4,2);
        return sale?.type===1&&cost?.type===1&&test.getCell(i,1,2)?.text===item.name&&
          test.getCell(i,6,2)?.type===1&&+test.getCell(i,6,2).text===+sale.text- +cost.text&&
          +test.getCell(i,6,2).text===(item.name==='Finance'?750000:1450000);
      });
      return {matches:ok.filter(Boolean).length,items:s.scenarios.length,
        digest:JSON.stringify([s.scenarios,prior,s.scenarioResults,s.scenarioShown])};
    }
    throw Error('Missing scenario worksheet.');
  }
  const a=test(fromBase64(encoded)),b=test(excelBytes());
  return {cases:a.items,matched:a.matches,reopened:b.matches,stable:a.digest===b.digest&&a.matches===b.matches};
}
async function main(){
  await runExamples({suite:'data-tables',folder,examples,get,check:checkCells,options:{dataTables:true},verify:verifyCells});
  await runExamples({suite:'scenarios',folder,examples:plans,get,check:checkPlans,
    verify:(name,r,n)=>{console.log(name,r.matched+'/'+n+' scenarios',r.reopened+'/'+n,'on reopen',r.stable?'stable':'changed');assert.equal(r.cases,n);return r}});
}
main().catch(error=>{console.error(error);process.exitCode=1});
