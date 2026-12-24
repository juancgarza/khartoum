// Offline compatibility checks only. Nothing in the worksheet imports this
// module, the reference implementation, or its Wasm binary.
const assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
require('./bundle.cjs');
const {engines,compile}=require('./pack.cjs');
const file=name=>fs.readFileSync(path.join(__dirname,name),'utf8');
async function main(){
  const iron=await import('@ironcalc/wasm-xlsx');
  const binary=fs.readFileSync(path.join(path.dirname(require.resolve('@ironcalc/wasm-xlsx')),'wasm_bg.wasm'));
  iron.initSync({module:binary});
  const html=compile();
  assert(!html.includes(binary.subarray(0,300).toString('base64')),'Worksheet contains the test engine');
  assert(!/\b(?:Iron|Codec)\.(?:Model|initSync|getTokens|quoteName)\b/.test(html));
  const wasm=new WebAssembly.Module(Buffer.from(engines().sheet,'base64'));
  assert.deepEqual(WebAssembly.Module.imports(wasm).map(i=>i.name),['kh_sheet_request']);
  const engine=new WebAssembly.Instance(wasm,{env:{kh_sheet_request(){throw Error('Unexpected macro call')}}}).exports;
  engine.__wasm_call_ctors();
  const api=vm.runInNewContext(file('blood-model.js')+'\n;({runBloodWorkbook,bloodResults,supportedFunctions})',{TextDecoder,TextEncoder});
  const known=api.supportedFunctions(engine);
  assert(known.size>=492);
  for(const name of Object.keys(require('./function-data.json')))assert(known.has(name),name);
  const reference=new iron.Model('Compatibility','en','UTC','en');
  try{
    reference.pauseEvaluation();
    const records=['T\tSheet1'];
    function set(x,y,raw){
      records.push(((y-1)*16384+x-1)+'\t'+raw);
      reference.setUserInput(0,y,x,raw);
    }
    for(let n=1;n<=16;n++){
      set(1,n,String(n));
      set(2,n,String(30-n*2));
      set(3,n,['a','b','a'][n%3]);
    }
    const cases=[
      'SUM(A1:A16)','PRODUCT(A1:A6)','AVERAGE(B2:B9)','COUNT(A1:C16)','COUNTA(A1:C16)','COUNTBLANK(A1:A20)',
      'MIN(B1:B16)','MAX(A1:A16)','MEDIAN(A1:A16)','LARGE(A1:A16,3)','SMALL(B1:B16,2)',
      'SUMIF(C1:C16,"a",A1:A16)','COUNTIFS(C1:C16,"a",B1:B16,">0")','SUMPRODUCT(A1:A16,B1:B16)',
      'IFERROR(1/0,"empty")','IF(AND(A1>0,B1>1),A2,0)','IFNA(NA(),4)','NOT(FALSE)','ISNUMBER(A1)','ISTEXT(C1)',
      'INDEX(B1:B16,4)','MATCH(3,A1:A16,0)','VLOOKUP(9,A1:C16,2,FALSE)','XLOOKUP(4,A1:A16,B1:B16)',
      'LEFT("North",3)','TRIM("  fast    horse  ")','SUBSTITUTE("open","e","a")','TEXTJOIN("-",TRUE,C1:C5)',
      'LEN("worksheet")','BIN2DEC("1010")','DEC2HEX(31)','CONVERT(3,"m","cm")','COMPLEX(2,3)',
      'ROUND(6.25,1)','ABS(-3)','GCD(30,18,24)','LCM(12,18)','SIN(0)','MOD(-5,3)','POWER(3,4)',
      'SLOPE(B1:B16,A1:A16)','CORREL(A1:A16,B1:B16)','TEXT(DATE(2026,2,1),"yyyy-mm-dd")','YEAR(DATE(2020,4,9))',
      'LET(tax,0.2,100*(1+tax))','LAMBDA(n,n*n)(6)','REDUCE(0,A1:A16,LAMBDA(total,item,total+item))',
      '1/0','NA()','3+2*4^2','(3+2)*4','A1&":"&C2',
      'BIN2HEX("1111")','OCT2DEC("377")','DEC2OCT(256)','HEX2DEC("FF")',
      'BITXOR(15,5)','BITOR(4,1)','BITAND(14,6)','BITLSHIFT(3,2)','BITRSHIFT(16,2)',
      'DELTA(3,3)','GESTEP(2,3)','IMABS("3+4i")','IMREAL("3-4i")','IMAGINARY("3-4i")',
      'IMSUM("2+3i","1+4i")','IMPRODUCT("3+2i","2-3i")','IMCONJUGATE("3+4i")',
      'MDETERM({1,2;3,4})','COMBIN(8,3)','PERMUT(8,3)','BASE(42,2)','DECIMAL("2A",16)',
      'ROMAN(2026)','ARABIC("MMXXVI")','FACTDOUBLE(9)','MULTINOMIAL(2,3,4)',
      'NORM.S.DIST(0,TRUE)','BINOM.DIST(2,4,0.5,FALSE)','EXPON.DIST(0,2,TRUE)',
      'AVERAGEIFS(A1:A16,C1:C16,"a")','INTERCEPT(B1:B16,A1:A16)','RSQ(B1:B16,A1:A16)',
      'FORECAST(20,B1:B16,A1:A16)','DEVSQ(A1:A16)','AVEDEV(A1:A16)','MEDIAN(B1:B16)',
      'ROUND(GEOMEAN(A1:A16),5)','ROUND(HARMEAN(A1:A16),5)','QUARTILE.INC(A1:A16,1)',
      'DAYS(DATE(2024,3,1),DATE(2024,2,28))','DAYS360(DATE(2020,1,1),DATE(2021,1,1))',
      'DOLLARDE(1.125,16)','DOLLARFR(1.125,16)','SYD(1000,100,9,1)',
    ];
    for(let n=1;n<=16;n++)cases.push('A'+n+'*2+B'+n,'SUM($A$1:A'+n+')','IF(B'+n+'>5,"big","small")');
    cases.forEach((f,i)=>set(4,i+1,'='+f));
    set(5,1,'=SEQUENCE(3,2,1,2)');
    set(7,1,'=SORT(A1:B16,2)');
    set(9,1,'=FILTER(A1:A16,C1:C16="b")');
    set(10,1,'=UNIQUE(C1:C16)');
    reference.resumeEvaluation();reference.evaluate();
    const output=api.runBloodWorkbook(engine,records.join('\n'),46000);
    const result=new Map(Array.from(api.bloodResults(output),r=>[r.id,r]));
    const errors=[];
    let checked=0;
    for(let x=4;x<=10;x++){
      for(let y=1;y<=(x===4?cases.length:17);y++){
        const expected=reference.getFormattedCellValue(0,y,x);
        const actual=result.get((y-1)*16384+x-1);
        if(expected===''&&!actual)continue;
        const type=reference.getCellType(0,y,x);
        const equal=actual?.type===type&&(type===1?Math.abs(+actual.text-Number(expected.replace(/[,$]/g,'')))<1e-8:actual.text===expected);
        checked++;
        if(!equal)errors.push({x,y,formula:x===4?cases[y-1]:undefined,expected,type,actual});
      }
    }
    assert.deepEqual(errors,[]);
    console.log(checked+' result and type comparisons passed. Blood exposes '+known.size+' functions.');
  }finally{reference.free()}
}
main().catch(error=>{console.error(error);process.exitCode=1});
