'use strict';
// Cross-format conversion tests, all files pinned. Read original caches with
// an independent decoder, then test both the live import and a cache-stripped
// XLSX export. Time and worksheet content are excluded from the receipt.
const assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path');
const {execFileSync}=require('node:child_process');
const {pathToFileURL}=require('node:url');
const {chromium}=require('../../khartoum/web/node_modules/playwright-core');
const {root,sha,download}=require('./excel-examples.cjs');
const folder=path.resolve(process.env.OFFICE_FILES||path.join(root,'benchmarks/.out/office'));
const app=path.join(root,'khartoum/Khartoum.html');
const sources={
  poi:'https://svn.apache.org/repos/asf/poi/trunk/test-data/spreadsheet/',
  cal:'https://raw.githubusercontent.com/tafia/calamine/master/tests/'
};
// Workbook, SHA-256, original tab count and live formula anchors.
const files=[
  ["poi/test.xltx", "9e1322b8e16429aaef818ced79d3a5b031dd593b13142708c186d82b92ec5178", 3, 0],
  ["poi/WithChartSheet.xlsx", "792b9f21afdb6b8b1f82345864ee15d55c17a1b54d71c250e82c87304385d362", 7, 0],
  ["poi/SampleSS.strict.xlsx", "cbfff2096b33055de1686ae99ff649f78f3cc97d7271c242840be6b40837f6e6", 3, 1],
  ["poi/SimpleStrict.xlsx", "dd6d2142e4c440c5cfaa241aa48883bfc0a76742b4531102dd41aea2f7a4d2ad", 2, 2],
  ["poi/sample.strict.xlsx", "0696839769a9e5b44639b64ca9b1b6bf18ce8fead412c28f11f98e6bbd658de0", 3, 1],
  ["poi/SimpleMacro.xlsm", "f76c986f4ebc25c2cc57c088b2511a1269f4bd61d6223a2ab58db351da348ba6", 3, 0],
  ["poi/FormulaEvalTestData.xls", "c2040c1fac1088f1e112abef197ae1f9bcb03547861783b89c1d4281a42049d1", 4, 1416],
  ["poi/MatrixFormulaEvalTestData.xls", "4d3c458a201f6577614d3a15d6102f2cc474ce862ae11e4ccfbb059447c25a72", 1, 36],
  ["poi/DateTimeToNumberTestCases.xls", "424f0d0c9a183458bfa3b7c09a8cbf4edcc9cec3d72b00e68e4bb0bf27292b6c", 2, 30],
  ["poi/3dFormulas.xls", "97a6c32bb985d75ca5dfd77ba37d2f20a9c40b5b06723046a5acaedd08a3ce38", 3, 6],
  ["poi/FormulaRefs.xls", "4ad5856035aadace3ee46bfe0ad8e26e8a31f1f39eb67f28e4524a84276976cd", 3, 4],
  ["poi/IfFormulaTest.xls", "c8a2cf41c7fff12fa223b76ecd62b5ca3c9f343cfc0bc9efe3b627040c06a772", 3, 2],
  ["poi/Simple.xlsb", "41b0c82bfa682f968d69e05e23137232d6c89ea4f24439786f0b779be319929b", 3, 0],
  ["poi/comments.xlsb", "d22daaebbc2a18d29cc3d6f1bb257cad1d880a32311a7def0b288f795b6340d6", 3, 0],
  ["poi/date.xlsb", "fbb969989aabed2e057b2ddfc4cfd10ef1f6ebe9b7697c3755283515158d5b09", 1, 0],
  ["poi/hyperlink.xlsb", "6675f4bde45d1291e1d56783b7abe2857f56837ca674c7877dfc125fb49a4724", 1, 0],
  ["poi/sample.xlsb", "8cf995ace93f9d0e3bf34b6bdb1355ff46db2d418f6f3fb7943fdc4ca1db4d1b", 3, 1],
  ["poi/testVarious.xlsb", "8c600e97d719b0266dcfb49c1872feb8d10c6ed12bc768ff16ace7dae555ebfc", 1, 3],
  ["cal/any_sheets.xlsb", "ad645571475f1e30875610fc51ad7726d8b7af296850135bc593e15ead0e28c6", 4, 0],
  ["cal/date.xlsb", "68d36adf4d4de3890209e786eeb89a98778d25158628f83e96587e652fbb4eca", 1, 0],
  ["cal/date_1904.xlsb", "afc2478a94822c624c44291c8455c172d6d45cc7828849f0168950b9230cb7d8", 1, 0],
  ["cal/formula_choose.xlsb", "0579be98d3be035e2632566027a5aaca18d7be3906a58b3751e1d7c399f81d95", 1, 4],
  ["cal/formula_error_values.xlsb", "f1a5f7813e153f4723e37fa1ff20b21f4486c996bf6c3da89f215100a53efa0f", 1, 7],
  ["cal/formula_reference_operators.xlsb", "95149ae97ad67f401ab1c77105308ba1a18cea4f4576e6056ca8fa98c71c4ba9", 1, 7],
  ["cal/formula_references.xlsb", "d14eaaf1ea21056f2cf4a5ed5440aefeba4440fe7f4293a1270d7ea50708e676", 2, 14],
  ["cal/formula_sheet_names.xlsb", "0daa623c51625bb13e27252dd85b86c33717e3b939b81949f1cb260dd490b38e", 21, 20],
  ["cal/formula_values.xlsb", "c34351496e7e2874504e272a696f3919da54c33939e78cafc877f1976a25a562", 1, 3],
  ["cal/shared_formulas.xlsb", "03885ad3e43def7e49e0e435b84b5132b3482354d703ee12eccbdbe00f15228f", 2, 1600],
  ["cal/merge_cells.xlsb", "ec7ddd036ed9e50a547cb9f77748911b0445a9c3d9ef0ffa09da448062c4407f", 1, 0],
  ["cal/macro_sheets.xlsm", "e0556fd4cb86f7539e80052e8bcffef23e3c3a50bd6772b5bbae28c3ba9062dc", 3, 1],
  ["cal/simple_range.xlsm", "4757c73be0ad3e0cb789dcf6c170df7ddf10160618986af41614278dc8ce6498", 1, 0],
  ["cal/any_sheets.xls", "efb61c9a60b826b18b251cd74bb80819fcf8eb566e74ef6130709dcd2f7e0590", 4, 0],
  ["cal/biff5_formula_ptg_ref.xls", "a267d8ff22703ec53f5af56eb4d285e027acb6db3b66a0a7f4de9d7b55925d63", 1, 1],
  ["cal/date.xls", "e3eb3391a371cc1e0b85d94b9f1dd94bbcedf19733ed0ca449e2d269af758e9e", 1, 0],
  ["cal/date_1904.xls", "331aa4058647a509cac802f988becde2c3963e7b6f34397585842e3e1d68fbfd", 1, 0],
  ["cal/formula-date-format.xls", "a9a193980a55e727baaa04ab2aa22cc2ef31b6b47ffa88701a7c357161ff4c1c", 1, 1],
  ["cal/formula_references.xls", "8762418037df8dbbcb4ede729855aa0060c5eb8f0cf87280987d18ef0b4edb76", 2, 16],
  ["cal/formula_sheet_names.xls", "6ac7668ece9d34af698bd9395edd1724cf396659a22976f99ce8aeac2366ca58", 21, 20],
  ["cal/shared_formulas.xls", "c80ca9417ebd9c932204817b1fb9b03e361f03cf96ee43657d93cfad7d0023d5", 2, 1600],
  ["cal/xls_formula.xls", "553f0417bacbb34c7755cbe7334ecc63f850cb099d02af503143a9c679278a87", 2, 3],
  ["cal/xls_formula_columns_beyond_z.xls", "b17a4489da16b39b0e2c329d4448ee9e6d09efb61c385971bc63b0df9b4c3c71", 1, 2],
  ["cal/any_sheets.ods", "1aef869b5e34ad735010ca37a27fcf081824fd45d2af351542a74d03e3fed01d", 4, 0],
  ["cal/date.ods", "d65f3198bc73f2fad356e1b097215fc2f9a833fb802638217e5adc27fbba0466", 1, 0],
  ["cal/merged_cells.ods", "64c7c278e497d32a7a54fe4c06d1db5e01a4741ed0fb7bde2817579d483c7301", 1, 0],
  ["cal/with-annotation.ods", "631d930dcef61a93684c5ccf1f62de84f8c79aabea47f95778377e6408aaecc8", 1, 0],
  ["cal/richtext_issue.ods", "044cadd9ceff023c2821f8d2db6cb4022759a6df09b2aee1c3d49c4cc904f444", 6, 3],
  ["cal/special_cells.ods", "12384e99c8b023f410de1fc102a5eda9950eb1358d7194028e71bc06cb70b767", 1, 0],
];
async function source(name,digest){
  const file=path.join(folder,name);
  if(!fs.existsSync(file)&&process.argv.includes('--download')){
    const [owner,filename]=name.split('/');
    const data=await download(sources[owner]+filename);
    assert.equal(sha(data),digest,name);
    fs.mkdirSync(path.dirname(file),{recursive:true});fs.writeFileSync(file,data,{flag:'wx'});
  }
  assert.equal(sha(fs.readFileSync(file)),digest,name);
  return file;
}
async function check({name,encoded,expected,detail}){
  const notes=[];
  const original=fromBase64(encoded);
  function fresh(bytes){
    // Binary readers return formula text in place of stored values. For
    // Open XML also physically strip <v> before importing or reopening.
    const parts=unpackWorkbook(bytes);
    for(const key of Object.keys(parts))if(/^xl\/worksheets\/.*\.xml$/.test(key)){
      const xml=xmlPart(parts,key);
      for(const c of descendants(xml,'c'))if(child(c,'f'))child(c,'v')?.remove();
      savePart(parts,key,xml);
    }
    return Codec.zipSync(parts,{level:0});
  }
  const doc=await openOfficeFile(name,officeXMLFile.test(name)?fresh(original):original);
  loadBook(doc);
  function state(reopened){
    const totals={tabs:book.sheets.length,formulas:0,inputs:0,links:0,notes:0,charts:0,merges:0,results:expected.length,live:0,matched:0};
    const values=[];
    for(const [i,s] of book.sheets.entries()){
      for(const [x,y,text] of entries(s)){
        const f=inputText(text).startsWith('='),value=model.getCell(i,y+1,x+1);
        if(f)totals.formulas++;else totals.inputs++;
        values.push([i,x,y,f,value?.type,value?.text]);
      }
      totals.links+=Object.keys(s.links||{}).length;
      totals.notes+=Object.keys(s.notes||{}).length;
      totals.charts+=s.plots?.length||0;
      totals.merges+=s.merges?.length||0;
    }
    for(const [i,x,y,type,raw] of expected){
      const cell=model.getCell(i,y+1,x+1),input=model.getCellContent(i,y+1,x+1);
      const live=!!(input.startsWith('=')||cell?.array?.ArrayChild||cell?.array?.DynamicChild);
      const same=!!cell&&type===cell.type&&(type===1?
        Math.abs(+cell.text-raw)<=1e-9*Math.max(1,Math.abs(raw),Math.abs(+cell.text)):
        cell.text===(type===4?(raw?'TRUE':'FALSE'):raw));
      if(live)totals.live++;
      if(live&&same)totals.matched++;
      if(detail&&!reopened&&(!live||!same)&&notes.length<24){
        const fn=input.match(/^=([A-Z.0-9_]+)\(/i)?.[1]||'expression';
        notes.push({tab:i+1,cell:ref(x,y),live,fn,type,got:cell?.type,error:cell?.type===16?cell.text:undefined});
      }
    }
    return {totals,values:JSON.stringify(values)};
  }
  const before=state(false);
  const saved=excelBytes();
  loadBook(fromExcel(fresh(saved),'After conversion'));
  const after=state(true);
  return {before:before.totals,after:after.totals,stable:before.values===after.values,notes};
}
async function main(){
  const report={app:sha(fs.readFileSync(app)),wasm:sha(fs.readFileSync(path.join(root,'khartoum/engine.wasm'))),results:[]};
  const paths=[];
  for(const [name,digest] of files)paths.push(await source(name,digest));
  const caches=JSON.parse(execFileSync(process.env.PYTHON||'python3',[path.join(__dirname,'office-cache.py'),...paths],
    {encoding:'utf8',maxBuffer:16*1024*1024}));
  const browser=await chromium.launch({executablePath:process.env.CHROME});
  const errors=[];
  try{
    const page=await browser.newPage({offline:true});
    page.on('pageerror',e=>errors.push(e.message));
    await page.goto(pathToFileURL(app).href,{timeout:60000});
    await page.waitForFunction(()=>window.khartoumReady);
    for(const [j,[name,digest,tabs,formulas]] of files.entries()){
      const encoded=fs.readFileSync(paths[j]).toString('base64');
      const {before,after,stable,notes}=await page.evaluate(check,{encoded,name,expected:caches[j],detail:process.argv.includes('--verbose')});
      console.log(name,before.matched+'/'+before.results,'saved results,',before.live,'live,',before.formulas,'formula anchors');
      for(const n of notes)console.log(JSON.stringify(n));
      assert.deepEqual(errors,[]);
      assert.equal(before.tabs,tabs,name);
      assert.equal(before.formulas,formulas,name);
      assert.deepEqual(before,after,name+' round trip');
      assert(stable,name+' cell values changed');
      report.results.push({name,digest,...before,stable});
    }
  }finally{await browser.close()}
  const totals={};
  for(const item of report.results)for(const [k,n] of Object.entries(item))if(typeof n==='number')totals[k]=(totals[k]||0)+n;
  console.log(report.results.length+' workbooks',JSON.stringify(totals));
  assert.equal(report.app,sha(fs.readFileSync(app)),'Application changed during checks');
  if(process.argv.includes('--receipt'))fs.writeFileSync(path.join(__dirname,'../results/office.json'),JSON.stringify(report,null,2)+'\n');
}
main().catch(e=>{console.error(e);process.exitCode=1});
