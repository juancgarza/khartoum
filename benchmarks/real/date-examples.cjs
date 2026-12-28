'use strict';
// Two public regression workbooks have dates but no formulas. Append probes to
// empty cells before the first calculation. Check both numeric and text paths
// again after a real XLSX export and import.
const path=require('node:path'),assert=require('node:assert/strict');
const {root,download,runExamples}=require('./excel-examples.cjs');
const folder=path.resolve(process.env.DATE_FILES||path.join(root,'benchmarks/.out/dates'));
const examples=[
  ['1904','5d661c1e7d68e2191878af84447a5c54ad837e152dc829b96087e5bad9a07122',1],
  ['tdf165180_date1904','23b1189f96c388559bc837b521902a465a5bec6a0b8833858c25f1e0c65f72b7',3]
];
const files=[
  'exceljs/exceljs/5bed18b45e824f409b08456b59b87430ded023ab/spec/integration/data/1904.xlsx',
  'LibreOffice/core/cc957e7c78a1099fb194ec3b5b47f95b854fbe14/sc/qa/unit/data/xlsx/tdf165180_date1904.xlsx'
];
const get=name=>download('https://raw.githubusercontent.com/'+files[examples.findIndex(e=>e[0]===name)]);
function check({encoded,name,verbose}){
  const cases=name==='1904'?[[1,3,0,'1904-01-01','1/1/04']]:[
    [0,0,60,'1904-03-01','Tuesday, March 01, 1904'],[0,1,37145,'2005-09-12','Monday, September 12, 2005'],
    [0,2,26536,'1976-08-26','Thursday, August 26, 1976']
  ];
  const open=(bytes,first)=>{
    const next=fromExcel(bytes,'Dates');
    if(!next.date1904)throw Error('Missing 1904 date flag.');
    if(first)for(const [x,y] of cases){
      const row=next.sheets[0].rows[y],addr=ref(x,y);
      if(row[2]||row[3])throw Error('Date probe would overwrite a cell.');
      row[2]='=TEXT('+addr+',"yyyy-mm-dd")';
      row[3]='=DATE(YEAR('+addr+'),MONTH('+addr+'),DAY('+addr+'))';
    }
    loadBook(next);
    const values=cases.map(([x,y])=>{
      const n=numberAt(x,y);
      return [n,groupDate(n),valueAt(2,y),numberAt(3,y),raw(2,y),raw(3,y),renderedValue(valueAt(x,y),n,styleAt(x,y))];
    });
    const hits=values.filter(([n,date,text,serial,c,d,display],i)=>n===cases[i][2]&&date===cases[i][3]&&
      date===text&&serial===n&&c.startsWith('=')&&d.startsWith('=')&&display===cases[i][4]).length;
    return {values,hits};
  };
  const a=open(fromBase64(encoded),true),b=open(excelBytes(),false);
  return {cases:cases.length,matched:a.hits,reopened:b.hits,stable:JSON.stringify(a)===JSON.stringify(b),
    details:verbose?a.values:undefined};
}
function verify(name,{details,...report},count){
  console.log(name,report.matched+'/'+count,'dates and formulas',report.reopened+'/'+count,'on reopen',report.stable?'stable':'changed');
  if(details)console.log(details);
  assert.equal(report.cases,count);
  return report;
}
if(require.main===module)runExamples({suite:'dates',folder,examples,get,check,verify})
  .catch(error=>{console.error(error);process.exitCode=1});
module.exports={examples};
