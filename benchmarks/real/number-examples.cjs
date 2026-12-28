// Compare unrounded worksheet values through both TEXT and the grid's
// number format path. The reference is the exact string saved by Excel
// in each Apache POI workbook, including optional digits and spaces.
'use strict';
const assert=require('node:assert/strict'),path=require('node:path');
const {root,download,runExamples}=require('./excel-examples.cjs');
const revision='71467e94b5b8e0d4365d71fe63848491836ef9ed';
const folder=path.resolve(process.env.NUMBER_FILES||path.join(root,'benchmarks/.out/number-formats'));
const get=name=>download('https://raw.githubusercontent.com/apache/poi/'+revision+'/test-data/spreadsheet/'+name+'.xlsx');
// Name, SHA-256, nonempty TEXT results, numeric inputs.
const examples=[
  ['59106','e89fb8a826a64aefd457b225d8fe875d26ecc5c08f979707cc7d7b92b4cac80d',1,1],
  ['DateFormatNumberTests','7e6063730fe424d81f40929e6a2d5edbfad326f7c3ce120fcc063421be7f2de5',10,10],
  ['DateFormatTests','16445dc0deba00671ee4315015a970d415ce9886da59c974532d946e99276c66',45,45],
  ['ElapsedFormatTests','c3e574f098855b4d28e618353337c10941fc01d8e6c320c46a79731d5425c7ca',50,50],
  ['FormatChoiceTests','c8a86eedc7da9b9f421210cd42bb1164df4d068f39c1b10768f8e780f4f58852',24,24],
  ['FormatConditionTests','96afa10c8f1f633fc2eaebf21a0883c96a8be2cc5f38fc8c2e826b5d9c140d4f',33,33],
  ['GeneralFormatTests','607ff06ff0295d0920d81b27e09b91e86301b9f3862d1d22b093f8f8c5a4de28',70,67],
  ['NumberFormatApproxTests','0ed1e83006006bde250044e4f776238b11baea158ef27cd4b95be2363b98004a',248,248],
  ['NumberFormatTests','a11d437ee538abe36d630a4795dd30d5823a68dce02a404a45e085dd49c4435d',325,325]
];
function check({encoded,verbose}){
  const cases=[],notes=[];
  function open(bytes,first){
    const files=unpackWorkbook(bytes),wb=xmlPart(files,'xl/workbook.xml'),rels=relationships(files,'xl/workbook.xml');
    for(const [i,tab] of descendants(wb,'sheet').entries()){
      const path=rels.get(tab.getAttributeNS(nsRel,'id')).target,xml=xmlPart(files,path);
      for(const c of descendants(xml,'c')){
        const f=child(c,'f'),v=child(c,'v');
        if(!f)continue;
        const address=attr(c,'r');
        // Templates have empty operands below the populated rows. Their
        // empty cache is not evidence of a calculated result.
        if(first&&/^A\d+$/.test(address)&&v?.textContent){
          if(attr(c,'t')!=='str')throw Error('Unexpected cache at '+address);
          cases.push({i,address,expected:readExcelString(v.textContent)});
        }
        v?.remove();
      }
      savePart(files,path,xml);
    }
    const data=fromExcel(Codec.zipSync(files,{level:1}),'Number formats');
    delete data.pendingResults;delete data.iterationSeeds;
    loadBook(data);
    return cases.map(({i,address})=>{
      const cell=ref=>{
        const [x,y]=position(ref);
        return model.getCell(i,y+1,x+1);
      };
      const [x,y]=position(address),formula=model.getCellContent(i,y+1,x+1);
      const m=/^=TEXT\(\s*([A-Z]+\d+)\s*,\s*(?:([A-Z]+\d+)|"([^"]*)")\s*\)$/i.exec(formula);
      if(!m)throw Error('Missing live TEXT at '+address);
      const input=cell(m[1]),value=cell(address),mask=m[2]?cell(m[2])?.text:m[3];
      if(!input||!value||!mask)throw Error('Unexpected inputs at '+address);
      let shown=null;
      if(input.type===1){
        const style={numFmt:mask};
        shown=showNumberSeparators(renderedValue(input.text,+input.text,style),style);
      }
      return [value.type,value.text,shown,mask,input.type,input.text];
    });
  }
  const before=open(fromBase64(encoded),true);
  const after=open(excelBytes(),false);
  const stable=JSON.stringify(before)===JSON.stringify(after);
  let matched=0,numbers=0,displayed=0;
  for(const [j,{address,expected}] of cases.entries()){
    const [kind,answer,shown]=before[j],exact=kind===2&&answer===expected;
    if(exact)matched++;
    if(shown!==null){numbers++;if(shown===expected)displayed++}
    if(verbose&&(!exact||shown!==null&&shown!==expected))notes.push({address,exact,displayed:shown===expected});
  }
  return {cases:cases.length,matched,numbers,displayed,stable,notes};
}
function verify(name,{notes,...r},cases,numbers){
  assert.equal(r.cases,cases,name);assert.equal(r.numbers,numbers,name);
  console.log(name,r.matched+'/'+cases,'formulas',r.displayed+'/'+numbers,'numeric displays');
  if(notes.length)console.log(notes.slice(0,10));
  return r;
}
if(require.main===module)runExamples({suite:'numbers',folder,examples,get,check,verify,
  accept:r=>r.matched===r.cases&&r.displayed===r.numbers
}).catch(e=>{console.error(e);process.exitCode=1});
module.exports={examples};
