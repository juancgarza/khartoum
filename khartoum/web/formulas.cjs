const ExcelJS=require('exceljs');
require('./harness.cjs')('Function help, dynamic arrays, user LAMBDA and helper export',async({p,assert,run,click,menu,go,press,exportFile,openFile})=>{
  await run(()=>loadBook({name:'Expressions',index:0,sheets:[
    sheet('Raw',[
      ['Units','Price','Team'],['1','8','A'],['2','7','B'],['3','6','A'],['4','5','A'],['5','4','B'],
    ]),sheet('Summary',[['=SUM(Raw!A2:A6)']])
  ]}));
  await menu('Formulas');
  const names=await run(()=>[...new Set([...supportedFunctions(engine),...Object.keys(adapters)])]);
  assert.equal(names.length,538);
  assert.equal(await p.locator('#functionList button').count(),names.length);
  await p.fill('#functionQuery','IMPORTTEXT');
  assert.match(await p.textContent('#functionInfo'),/delimiter/);
  await p.fill('#functionQuery','XLOOKUP');
  assert.match(await p.textContent('#functionInfo'),/lookup_array/);
  await p.fill('#functionQuery','REDUCE');await press('Enter');
  assert.equal(await p.inputValue('#editor'),'=REDUCE(');
  await press('Escape');await menu('Formulas');await click('New function…');
  await p.fill('.panel input[aria-label=Name]','NET_TOTAL');
  await p.fill('.panel input[aria-label=Parameters]','qty, price, tax');
  await p.fill('.panel textarea','=ROUND(qty*price*(1+tax),2)');
  await p.click('.panel .primary');
  assert.equal(await p.locator('.panel[open]').count(),0,await p.locator('.problem').allTextContents().then(v=>v.join(' ')));
  await go('D2');await p.keyboard.type('=net_t');await press('Tab');
  assert.equal(await p.inputValue('#editor'),'=NET_TOTAL(');
  await p.keyboard.type('A2,B2,0.2)');await press('Enter');
  assert.equal(await run(()=>valueAt(3,1)),'9.6');
  await go('A2');await p.click('#cell-A2',{button:'right'});await click('Inspect cell…');
  const deps=await p.locator('.relation').allTextContents();
  assert(deps.some(text=>text.includes('Summary')&&text.includes('A1')));
  assert(deps.some(text=>text.includes('D2')));
  await press('Escape');
  const cases=[
    ['INDIRECT("R2C1",FALSE)',1],['ENCODEURL("blue / red")','blue%20%2F%20red'],
    ['CHAR(128)','€'],['CODE("€")',128],['CODE("😀")',63],['UNICODE("😀")',128512],
    ['ASC("ＡＢＣ")','ＡＢＣ'],['DBCS("ﾋﾞﾀﾐﾝ")','ﾋﾞﾀﾐﾝ'],['JIS("A2")','Ａ２'],['BAHTTEXT(1234)','หนึ่งพันสองร้อยสามสิบสี่บาทถ้วน'],
    ['EUROCONVERT(1.2,"DEM","EUR")',.61],['TEXT(DATE(2024,2,29),"dd/mm/bbbb")','29/02/2567'],
    ['NUMBERVALUE("2.50,027%","a",".")',2500.27],['MATCH(2,A2:A6,C2)','#REF!'],['MATCH(2,A2:A6,"A")','#VALUE!'],
    ['SUM(A2:A6)',15],['PRODUCT(A2:A6)',120],['SUMIF(C2:C6,"A",A2:A6)',8],
    ['SUMIFS(A2:A6,C2:C6,"B",B2:B6,"<6")',5],['COUNTIFS(A2:A6,">2",C2:C6,"A")',2],['COUNTBLANK(A2:A8)',2],
    ['AVERAGEIF(C2:C6,"A",A2:A6)',8/3],['AVERAGEIFS(A2:A6,B2:B6,">5")',2],
    ['MAXIFS(A2:A6,C2:C6,"A")',4],['MINIFS(A2:A6,C2:C6,"B")',2],['SUMPRODUCT(A2:A6,B2:B6)',80],
    ['SUBTOTAL(9,A2:A6)',15],['SQRT(81)',9],['CEILING.MATH(8.3,2)',10],['MROUND(12,5)',10],
    ['LOG10(100)',2],['PI()',Math.PI],['SIN(PI()/2)',1],['ABS(-77)',77],['FACT(5)',120],
    ['ROUND(6.25,1)',6.3],['MOD(-5,3)',1],['GCD(6,18,30)',6],['LCM(8,6)',24],
    ['MEDIAN(A2:A6)',3],['STDEV.S(A2:A6)',Math.sqrt(2.5)],['SLOPE(B2:B6,A2:A6)',-1],
    ['CORREL(A2:A6,B2:B6)',-1],['RANK.EQ(4,A2:A6)',2],['PERCENTILE.INC(A2:A6,0.75)',4],
    ['IFERROR(1/0,"empty")','empty'],['IFNA(NA(),77)',77],['IF(AND(TRUE,NOT(FALSE)),1,0)',1],
    ['IFS(A2>1,"x",TRUE,"y")','y'],['SWITCH(C2,"A","Acorn","B","Bee")','Acorn'],
    ['XLOOKUP(3,A2:A6,B2:B6)',6],['VLOOKUP(4,A2:C6,2,FALSE)',5],['INDEX(B2:B6,MATCH(4,A2:A6,0))',5],
    ['XMATCH(2,A2:A6)',2],['HLOOKUP("Price",A1:C6,2,FALSE)',8],['INDIRECT("A"&5)',4],['OFFSET(A2,2,1)',6],
    ['CONCAT("KH","12")','KH12'],['TEXTJOIN("-",TRUE,C2:C4)','A-B-A'],['TEXTAFTER("feed:horse",":")','horse'],
    ['TEXTBEFORE("feed:horse",":")','feed'],['TRIM("  Iron    Calc  ")','Iron Calc'],['EXACT("dog","DOG")','FALSE'],
    ['LEN("abcd")',4],['PROPER("SHEET TEST")','Sheet Test'],['REGEXREPLACE("hold 25","[0-9]+","-")','hold -'],
    ['DATE(2026,5,7)','5/7/2026'],['YEAR(DATE(2026,5,7))',2026],['DAYS(DATE(2026,2,1),DATE(2026,1,1))',31],
    ['NETWORKDAYS(DATE(2026,1,5),DATE(2026,1,9))',5],['PMT(0,12,1200)','-$100.00'],
    ['BIN2DEC("1010")',10],['DEC2HEX(31)','1F'],['CONVERT(3,"m","cm")',300],['COMPLEX(2,3)','2+3i'],
    ['ISNUMBER(A2)','TRUE'],['ISBLANK(A7)','TRUE'],['ISFORMULA(D2)','TRUE'],['FORMULATEXT(D2)','=NET_TOTAL(A2,B2,0.2)'],
    ['LET(units,5,price,10,units*price)',50],['LAMBDA(n,n^2)(8)',64],['REDUCE(0,A2:A6,LAMBDA(acc,num,acc+num))',15],
    ['COUNTUNIQUE(C2:C6)',2],['JOIN("-",UNIQUE(C2:C6))','A-B'],['REGEXMATCH("KH-12","KH-[0-9]+")','TRUE'],
    ['ISBETWEEN(5,3,10)','TRUE'],['SPARKLINE(A2:A6)','▁▃▅▆█'],['ADD(8,4)',12],['MINUS(8,4)',4],['DIVIDE(8,4)',2],['MULTIPLY(8,4)',32],
    ['TO_TEXT(46)','46'],['1/0','#DIV/0!'],['NO_SUCH_FORMULA(8)','#NAME?']
  ];
  const results=await run(list=>{
    writeCells(()=>list.forEach(([f],j)=>set(5,j,'='+f)));
    return list.map((_,j)=>valueAt(5,j));
  },cases);
  const wrong=cases.flatMap(([name,expected],i)=>((typeof expected==='number'?Math.abs(+results[i]-expected)<1e-6:expected===results[i])?[]:[[name,expected,results[i]]]));
  assert.deepEqual(wrong,[]);
  console.log(cases.length+' scalar checks passed');
  const arrays=[
    ['MAP(A2:A6,LAMBDA(num,num*2))',0,4,'10'],['SCAN(0,A2:A6,LAMBDA(acc,num,acc+num))',0,4,'15'],
    ['BYROW(A2:B6,LAMBDA(row_data,SUM(row_data)))',0,2,'9'],['MAKEARRAY(3,2,LAMBDA(rr,cc,rr*cc))',1,2,'6'],
    ['SORT(A2:B6,2,1)',0,0,'5'],['UNIQUE(C2:C6)',0,1,'B'],['FILTER(A2:B6,C2:C6="A")',1,2,'5'],
    ['SEQUENCE(3,2,1,2)',1,2,'11'],['TRANSPOSE(A2:B6)',4,1,'4'],['ARRAYFORMULA(A2:A6*B2:B6)',0,2,'18'],
    ['ARRAY_CONSTRAIN(A2:B6,2,2)',1,1,'7'],['SPLIT("East,West",",")',1,0,'West'],['FLATTEN(A2:B6)',0,3,'7'],
    ['FILTERXML("<k><m>Hay</m><m>Feed</m></k>","//m")',0,1,'Feed']
  ];
  // Leave room for the 10-row FLATTEN result before the next anchor.
  const stride=12;
  const spill=await run(({list,stride})=>{
    writeCells(()=>list.forEach(([f],j)=>set(7,j*stride,'='+f)));
    return list.map(([,dx,dy],j)=>valueAt(7+dx,j*stride+dy));
  },{list:arrays,stride});
  assert.deepEqual(spill,arrays.map(t=>t[3]));
  console.log(arrays.length+' spill checks passed');
  const xlsx=await exportFile('Excel workbook (.xlsx)');
  const w=new ExcelJS.Workbook();await w.xlsx.load(xlsx);assert.equal(w.worksheets[0].getCell('D2').result,9.6);
  await openFile('Named.xlsx',xlsx);await p.waitForFunction(()=>book.name==='Named');
  assert.equal(await run(()=>valueAt(3,1)),'9.6');
  assert.equal(await run(()=>valueAt(7,4)),'10');
  assert.equal(await run(stride=>valueAt(7,9*stride+2),stride),'18');
  assert.match(w.worksheets[0].getCell('H'+(13*stride+1)).formula,/_xlfn\.FILTERXML/);
  assert.equal(await run(stride=>valueAt(7,13*stride+1),stride),'Feed');
});
