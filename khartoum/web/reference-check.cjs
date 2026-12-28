'use strict';
// An independent cell-by-cell oracle. No calls back into the formula
// parser to construct expected totals, even for cross-sheet area lists.
const assert=require('node:assert/strict');
const {BloodWorkbook}=require('./model-node.cjs').loadModel();
const book=new BloodWorkbook(['Summary',"Lane, O'Brien"]),checks=[];
let state=17836;
const pick=n=>{state=(Math.imul(1664525,state)+1013904223)>>>0;return (state>>>8)%n};
const tab="'Lane, O''Brien'!";
const label=(x,y)=>String.fromCharCode(65+x)+(y+1);
const grid=Array.from({length:19},(_,y)=>Array.from({length:9},(_,x)=>{
  const n=pick(137)-24;
  book.setUserInput(1,y+1,x+1,''+n);return n;
}));
function rectangle(){
  const l=pick(9),t=pick(19),r=l+pick(9-l),d=t+pick(19-t),ids=[];
  for(let y=t;y<=d;y++)for(let x=l;x<=r;x++)ids.push(y*9+x);
  const start=label(l,t),end=label(r,d);
  return {l,t,r,d,ids,formula:tab+(pick(2)?start+':'+end:end+':'+start)};
}
const number=id=>grid[Math.floor(id/9)][id%9],sum=ids=>ids.reduce((t,k)=>t+number(k),0);
function check(formula,value){
  book.setUserInput(0,checks.length+1,1,'='+formula);
  checks.push([formula,String(value)]);
}
for(let n=0;n<256;n++){
  const blocks=Array.from({length:2+pick(4)},rectangle);
  const chosen=pick(blocks.length),{l,t,r,d}=blocks[chosen],x=l+pick(r-l+1),y=t+pick(d-t+1);
  const cells=blocks.flatMap(range=>range.ids),source=blocks.map(range=>range.formula).join(',');
  const name='Block_'+n;
  const area=n<32?name:'('+source+')';
  if(n<32)book.newDefinedName(name,null,source);
  const target=rectangle();
  const filtered=blocks.map(b=>b.ids.filter(id=>target.ids.includes(id))).filter(a=>a.length);
  const overlap=area+' '+target.formula;
  check('SUM('+area+')',sum(cells));
  check('COUNT('+area+')',cells.length);
  check('MAX('+area+')',Math.max(...cells.map(number)));
  check('MIN('+area+')',Math.min(...cells.map(number)));
  check('AREAS('+area+')',blocks.length);
  check('INDEX('+area+','+(y-t+1)+','+(x-l+1)+','+(chosen+1)+')',grid[y][x]);
  check('SUM(INDEX('+area+',0,0,'+(chosen+1)+'))',sum(blocks[chosen].ids));
  check('AREAS('+overlap+')',filtered.length||'#NULL!');
  check('SUM('+overlap+')',filtered.length?sum(filtered.flat()):'#NULL!');
  check('SUM('+target.formula+' '+blocks[0].formula+')',(()=>{const a=blocks[0].ids.filter(k=>target.ids.includes(k));return a.length?sum(a):'#NULL!'})());
}
// For nonempty rows compute the expected answers by visiting the actual
// orders. For a million generated rows use a separate integer summation.
for(let n=0;n<64;n++){
  const x=pick(9),c=String.fromCharCode(65+x),range=tab+c+':'+c;
  const min=1+pick(99),positions=grid.flatMap((row,i)=>row[x]>=min?[i+1]:[]);
  check('MAX(('+range+'>='+min+')*ROW('+range+'))',positions.at(-1)||0);
  check('SUM(IF('+range+'>='+min+',ROW('+range+'),0))',positions.reduce((s,k)=>s+k,0));
  check('SUM(ROW('+range+')*'+range+')',grid.reduce((s,row,i)=>s+row[x]*(i+1),0));
  const count=250001+pick(798576),start=pick(53)-26,step=pick(15)-7;
  const series='SEQUENCE('+count+',1,'+start+','+step+')';
  let total=0;
  for(let i=0;i<count;i++)total+=start+i*step;
  check('SUM('+series+')',total);
  check('INDEX('+series+','+count+')',start+(count-1)*step);
}
// Stay within the exact integer range for every term and partial sum.
// These expected results never use a closed-form series or moment.
for(let n=0;n<64;n++){
  const count=250001+pick(24000),x0=pick(501)-250,y0=pick(501)-250,dx=pick(2)?1:-1,dy=pick(2)?1:-1;
  const seq=(x,d)=>'SEQUENCE('+count+',1,'+x+','+d+')';
  const threshold=pick(100)-50,sign=pick(2)?'<=':'>',op=pick(2)?'=':'<>';
  let dot=0,retained=0,matches=0;
  for(let i=0;i<count;i++){
    const x=x0+i*dx,y=y0+i*dy;
    dot+=x*y;
    if(sign==='<='?x<=threshold:x>threshold)retained+=y;
    if(op==='='?x===threshold:x!==threshold)matches++;
  }
  const left=seq(x0,dx),right=seq(y0,dy);
  check('SUMPRODUCT('+left+','+right+')',dot);
  check('SUM(IF('+left+sign+threshold+','+right+',0))',retained);
  check('SUM(--('+left+op+threshold+'))',matches);
}
book.evaluate();
for(const [i,[formula,value]] of checks.entries())assert.equal(book.getCell(0,i+1,1).text,value,formula);
console.log(checks.length+' reference and sequence results agree with individually enumerated values');

// A few thousand stored values, including row 1,048,576. Compare
// arbitrary column rectangles and pairs against explicit row objects.
const sparse=new BloodWorkbook(['Output','Orders']),physical=new Map(),summaries=[];
for(let i=0;i<440;i++){
  const y=i?1+pick(1048575):1048576,values=physical.get(y)||Array(10).fill(null);
  for(let x=0;x<10;x++)if(!i||pick(4)!==0){
    const value=pick(1000)-500;values[x]=value;sparse.setUserInput(1,y,x+1,String(value));
  }
  physical.set(y,values);
}
function expect(formula,value){
  sparse.setUserInput(0,summaries.length+1,1,'='+formula);
  summaries.push([formula,value]);
}
const area=(x,w)=>'Orders!'+String.fromCharCode(65+x)+':'+String.fromCharCode(64+x+w);
for(let i=0;i<64;i++){
  const width=1+pick(7),a=pick(11-width),b=pick(11-width),source=area(a,width);
  let total=0,count=0,product=0;
  for(const row of physical.values())for(let j=0;j<width;j++){
    if(row[a+j]!=null){count++;total+=row[a+j]}
    product+=(row[a+j]??0)*(row[b+j]??0);
  }
  expect('SUM('+source+')',total);
  expect('COUNTBLANK('+source+')',1048576*width-count);
  expect('COUNT('+source+')',count);
  expect('SUMPRODUCT('+source+','+area(b,width)+')',product);
}
sparse.evaluate();
for(const [i,[formula,value]] of summaries.entries())assert.equal(sparse.getCell(0,i+1,1).text,String(value),formula);
console.log(summaries.length+' sparse full-column results agree with '+physical.size+' scattered rows');

// Generate both notations independently, including full bands, mixed
// anchors, leading Unicode, quoted addresses and structured selectors.
const {book:style,canonicalFormula,formulaR1C1}=require('./model-node.cjs').loadModel();
style.r1c1=true;
style.formulaLanguage='fr';
style.formulaSyntax='decimalComma';
assert.equal(canonicalFormula('=SOMME(R1C1:R2C1;1,25)',3,4),'=SUM($A$1:$A$2,1.25)');
delete style.formulaLanguage;
delete style.formulaSyntax;
const letters=n=>{
  let name='';
  for(n++;n;n=Math.floor((n-1)/26))name=String.fromCharCode(65+(n-1)%26)+name;
  return name;
};
function coordinate(x,y,kind){
  const row=pick(1048576),column=pick(16384),rx=pick(2),ry=pick(2);
  const a=(kind===1?'':(rx?'':'$')+letters(column))+(kind===2?'':(ry?'':'$')+(row+1));
  const relative=v=>v?'['+v+']':'';
  const r=(kind===2?'':'R'+(ry?relative(row-y):row+1))+(kind===1?'':'C'+(rx?relative(column-x):column+1));
  return [a,r];
}
let converted=0;
for(let j=0;j<8192;j++){
  const x=pick(16384),y=pick(1048576),axis=pick(3);
  const a=coordinate(x,y,axis),b=coordinate(x,y,axis);
  const begin='=IF("🐎R3C2"="A1", SUM('+(j%3===0?tab:j%3===1?'Q1:Q3!':'') ;
  const end='),Orders[[#Data],[R1C1]])';
  const [standard,alternate]=[0,1].map(i=>begin+a[i]+(axis&&i&&a[i]===b[i]?'':':'+b[i])+end);
  assert.equal(formulaR1C1(standard,x,y),alternate);
  assert.equal(canonicalFormula(alternate,x,y),standard);
  converted+=2;
}
for(const [source,rc] of [
  ['=INDEX(2:2,1)','=INDEX(R[-1],1)'],['=COUNTIF(B:B,"R1")','=COUNTIF(C[-1],"R1")'],
  ['=LET(r,A1,r+1)','=LET(r,R[-2]C[-2],r+1)'],['=SUM(C3#)','=SUM(RC#)'],
  ['=MyTable[R]+Data[@C]+C3.[R1C1]','=MyTable[R]+Data[@C]+RC.[R1C1]'],
  ['=INDIRECT("R[-1]C",FALSE)+[3]Costs!A$5','=INDIRECT("R[-1]C",FALSE)+[3]Costs!R5C[-2]']
]){
  assert.equal(formulaR1C1(source,2,2),rc);assert.equal(canonicalFormula(rc,2,2),source);converted+=2;
}
assert.equal(canonicalFormula('=R0C+#REF!+RC[1]+RC[-1]+R1048577C1',0,0),'=#REF!+#REF!+B1+#REF!+#REF!');
console.log(converted+' A1 and R1C1 notation checks passed');
