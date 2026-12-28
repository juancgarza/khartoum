'use strict';
const test=require('node:test'),assert=require('node:assert/strict'),vm=require('node:vm');
const program=require('./scanner.cjs').scanner();
// Run only the fixed bundle emitted by the build. Never evaluate a formula.
const scan=vm.runInNewContext(program+'\nworksheetScan.calls');
const index=new Set(['SUM','ABS','MIN','MAX','AVERAGE','LEN']);
const check=(text,...names)=>assert.deepEqual(Array.from(scan(text,index)),names);

test('nested calls appear once in order, including an unfinished paste',()=>{
  check('=IFERROR(SUM(A1:A20)/sum(B:B),ROUND(ABS(D2),1))','IFERROR','SUM','ROUND','ABS');
  check('=@_xlfn.XLOOKUP (C2,_xlfn._xlws.FILTER(A:A,A:A>0),','XLOOKUP','FILTER');
  check('=_xlfn.FORECAST.ETS.SEASONALITY(A1:A60,B1:B60)','FORECAST.ETS.SEASONALITY');
  check('=1+(A2*B1)');
});
test('skip string contents, quoted sheets, table headings and field names',()=>{
  check('=IF(A1,"=SUM(1)+""MIN(""",LEN("XLOOKUP("))','IF','LEN');
  check("=ABS('COUNT(3)''s'!C1)+A1.[MAX(3)]","ABS");
  check('=SUM(Sales[[#Data],[MIN(2)]])+ABS([@Rate])','SUM','ABS');
  check('=COUNT(Orders[ROUND(3)','COUNT');
  check('=UPPER("unfinished (SUM(','UPPER');
});
test('recognize LET and LAMBDA scopes, including nested and prefixed locals',()=>{
  check('=LET(price;LAMBDA(x;ROUND(x;2));price(5))','LET','LAMBDA','ROUND');
  check('=_xlfn.LET(_xlpm.F,_xlfn.LAMBDA(_xlpm.X,ABS(_xlpm.X)),_xlpm.F(B1))','LET','LAMBDA','ABS');
  check('=LET(f,LAMBDA(x,x),f(7))+f(3)','LET','LAMBDA','F');
  check('=LAMBDA(SUM,SUM(2))(ABS)','LAMBDA');
  check('=LAMBDA([x],IF(ISOMITTED(x),0,x))()','LAMBDA','IF','ISOMITTED');
});
test('include known callback names and exclude ordinary references',()=>{
  check('=BYROW(A1:B5,SUM)+MAP(A1:A5,ABS)','BYROW','SUM','MAP','ABS');
  check('=LET(SUM,LAMBDA(x,x),BYCOL(A:B,SUM))','LET','LAMBDA','BYCOL');
  check('=GROUPBY(A:A,B:B,HSTACK(SUM,AVERAGE))','GROUPBY','HSTACK','SUM','AVERAGE');
  check('=IF(A3,SUM,Sales[MIN])','IF');
});
test('custom calls, quoted values and long formulas are only lexed',()=>{
  check('=MY.QUOTE("https://invalid.example/SUM(",RÉSULTAT(B1))','MY.QUOTE','RÉSULTAT');
  check('=SUM('+('MIN(A1)+'.repeat(950))+'1)','SUM','MIN');
  check('=HYPERLINK("https://example.org", "<script>COUNT(2)")','HYPERLINK');
});
