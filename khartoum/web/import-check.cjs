'use strict';
// Generate known fields first, quote them, then check the actual released
// Blood decoder and formula spill. No host CSV parser or workbook cache.
const assert=require('node:assert/strict');
const {engine,runBloodWorkbook,BloodWorkbook}=require('./model-node.cjs').loadModel();
const runtime={...engine,calculate_workbook:engine.import_text};
const parse=task=>JSON.parse(runBloodWorkbook(runtime,JSON.stringify(task),45501.25));
let checked=0,rounds=0;
const check=(actual,expected)=>{assert.deepEqual(actual,expected);checked+=expected.length;rounds++};
function csv(rows,sep,newline){
  return rows.map((row,i)=>row.map((v,j)=>!v||v.includes(sep)||/["\r\n]/.test(v)||(i+j)%4===1?
    '"'+v.replaceAll('"','""')+'"':v).join(sep)).join(newline)+newline;
}
const source=['','007','kit','Dr. Wells',' North ','Lamb,\nRose','one\rtwo','"',"'","co,op","=WEBSERVICE(A1)",'+ABC','TRUE','#N/A','Ɓ','🏇','——','é🐴','2001-01-01','""word"','a\tb'];
for(const sep of [',',';;','\t','🌷','|','ø','abcdef','一🥲']){
  const rows=Array.from({length:47},(_,j)=>Array.from({length:8},(_,i)=>i===3&&j%4?sep:source[(i*13+j*5)%source.length]));
  for(const [skip_rows,take_rows,newline] of [[0,70,'\r\n'],[-8,7,'\r'],[4,-13,'\n'],[-18,-30,'\r\n']]){
    const text=csv(rows,sep,newline);
    const layout={delimiter:sep,kinds:rows[0].map(()=>'text'),skip_rows,take_rows};
    const result=parse({layout,text});
    const skipped=skip_rows<0?rows.slice(0,skip_rows):rows.slice(skip_rows);
    const want=take_rows<0?skipped.slice(take_rows):skipped.slice(0,take_rows);
    assert.deepEqual([result.total,result.height,result.width],[47,want.length,8]);
    check(result.cells,want.flat().map(v=>v&&'s'+v));
  }
}
for(const len of [1,2,3,4,5,6,7,8,9,14,37,109,132]){
  const chars=Array.from({length:len},(_,i)=>['5','ŵ','松','👢'][i%4]);
  const breaks=[2,5,6,19,20,25,46,100];
  const output=parse({layout:{breaks,kinds:Array(9).fill('text')},text:chars.join('')});
  const expect=[...breaks,len].map((end,i)=>chars.slice(i?breaks[i-1]:0,end).join(''));
  check(output.cells,expect.map(v=>v&&'s'+v));
}
for(const locale of ['de-DE','fr-FR','es-ES','en-US','es-MX','en-GB','en-IN','it-IT','pt-BR','nl-NL','de-CH']){
  const numbers=Array.from({length:450},(_,i)=>(i-190)*5141.25),fmt=new Intl.NumberFormat(locale,{minimumFractionDigits:2});
  const input=csv(numbers.map(n=>[fmt.format(n)]),',','\r\n');
  const result=parse({layout:{delimiter:','},locale,text:input});
  check(result.cells,numbers.map(n=>'n'+n));
}
const table=Array.from({length:15000},(_,y)=>[String(y+1),'Gate '+y,'12.50',y%2?'TRUE':'FALSE','=1+2']);
const workbook=new BloodWorkbook(['Data']);
workbook.textFiles=[{path:'data',encoding:'utf-8',text:csv(table,',','\n')}];
workbook.setUserInput(0,1,1,'=IMPORTCSV("data")');
workbook.setUserInput(0,1,6,'=SUM(CHOOSECOLS(A1#,3))');
workbook.setUserInput(0,1,7,'=ISLOGICAL(D45)');
workbook.setUserInput(0,1,8,'=ISTEXT(E1)');
workbook.evaluate();
const get=(x,y)=>workbook.getFormattedCellValue(0,y+1,x+1);
check([get(5,0),get(6,0),get(7,0)],['187500','TRUE','TRUE']);
for(const [y,row] of table.entries())check(row.map((_,x)=>get(x,y)),[row[0],row[1],'12.5',row[3],row[4]]);
for(const text of ['"unterminated,','"hello"x','"x\none','"quote""'])assert.throws(()=>parse({layout:{delimiter:','},text}),/#VALUE!/);
assert.throws(()=>parse({layout:{delimiter:','},text:','.repeat(16384)}),/#SIZE!/);
assert.throws(()=>parse({layout:{},text:'x'.repeat(32768)}),/#SIZE!/);
assert.throws(()=>parse({layout:{},text:'x\t'.repeat(599)+'\n'+'x\n'.repeat(499)}),/#SIZE!/);
const malicious=['=WEBSERVICE("https://example.test")','@SUM(A1:A9)',"+Table1",'#DIV/0!'];
check(parse({layout:{},lines:malicious}).cells,malicious.map(v=>'s'+v));
console.log(checked.toLocaleString('en-US')+' checks across '+rounds.toLocaleString('en-US')+' cases, including 75,000 formula spill cells, Unicode fields, quoted line endings and 11 locales');
