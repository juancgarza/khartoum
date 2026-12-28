#!/usr/bin/env node
// Inspect only the files named on the command line. Never pass input names,
// source workbooks or individual changed values to the report generator.
'use strict';
const fs=require('node:fs');
const path=require('node:path');
const {pathToFileURL}=require('node:url');
const {createHash}=require('node:crypto');
const {parseArgs}=require('node:util');
const {chromium}=require('playwright-core');
const {buildReport,inspectSummary}=require('./audit-report.cjs');

const app=path.resolve(__dirname,'../Khartoum.html'),url=pathToFileURL(app).href;
const limit=64*1024*1024;
const usage='Usage: node audit-files.cjs [--out NEW_DIRECTORY] [--strict] FILE.xlsx ...\n'+
  'Reads XLSX, XLSM, XLTX and XLTM locally. Files are numbered in argument order.\n'+
  'Writes count-only JSON to stdout. --out also saves JSON, XLSX, Khartoum and offline HTML.\n'+
  'Exit 1 for failures or invalid arguments. --strict also exits 2 if review is needed.\n';
const progress=message=>process.stderr.write(message+'\n');
function options(args){
  const parsed=parseArgs({args,allowPositionals:true,options:{
    out:{type:'string'},strict:{type:'boolean'},help:{type:'boolean',short:'h'}
  }});
  if(parsed.values.help)return {help:true};
  if(!parsed.positionals.length||parsed.values.out==='')throw Error('Arguments');
  return {...parsed.values,files:parsed.positionals};
}

async function withPage(browser,fn){
  const ctx=await browser.newContext({offline:true,serviceWorkers:'block',acceptDownloads:false,
    viewport:{width:1520,height:920}});
  let timer;
  try{
    let remote=false,scriptError=false;
    await ctx.route('**/*',route=>{
      const address=route.request().url();
      if(address===url||address.startsWith('blob:')||address.startsWith('data:'))return route.continue();
      remote=true;
      return route.abort();
    });
    const p=await ctx.newPage();
    p.on('pageerror',()=>{scriptError=true});
    p.on('dialog',d=>d.dismiss());
    p.on('popup',tab=>tab.close().catch(()=>{}));
    const task=async()=>{
      await p.goto(url,{timeout:45000});
      await p.waitForFunction(()=>window.khartoumReady&&document.fonts.status==='loaded');
      const result=await fn(p);
      if(remote||scriptError)throw Error('Unexpected workbook behavior');
      return result;
    };
    const timeout=new Promise((_,reject)=>{
      timer=setTimeout(()=>reject(Error('Timed out')),180000);
    });
    return await Promise.race([task(),timeout]);
  }finally{
    clearTimeout(timer);
    await ctx.close().catch(()=>{});
  }
}

// This function runs in a disposable page using the normal Excel reader,
// Blood evaluator and Export > Excel compatibility > Test XLSX workflow.
async function inspectInput(format){
  const file=$('audit-input').files[0];
  if(!file||file.size>64*1024*1024)return {failed:'Read failed'};
  const bytes=new Uint8Array(await file.arrayBuffer());
  try{
    loadBook(await openOfficeFile('Input.'+format,bytes));
  }catch{return {failed:'Open failed'}}
  const incoming=importChecks.get(book);
  if(!incoming)return {failed:'Check unavailable'};
  const features=officeFeatures(book);
  const data={
    sheets:book.sheets.length,formulas:incoming.formulas,checked:incoming.checked,
    matched:incoming.matched,changes:incoming.changes,missing:incoming.missing,
    held:incoming.held,skipped:incoming.skipped,iteration:incoming.iteration,
    concealed:incoming.hidden,trailing:incoming.trailing||0,warnings:book.importWarnings?.length||0,
    dateSystem:book.date1904?1904:1900,names:book.names?.length||0,
    hidden:features['Hidden sheets'],tables:features.Tables,pivots:features.PivotTables,
    charts:features.Charts,shapes:features.Shapes,pictures:features.Pictures,rules:features.Rules,
    validations:features.Validations,controls:features['Form controls'],links:workbookLinkGroups().length
  };
  try{
    const {report}=inspectExcelExport();
    return {...data,exportChanges:report.changes,exportNotes:report.notes.length,exportHeld:report.held};
  }catch{return {...data,failed:'Export failed'}}
}
const numericKeys=['sheets','formulas','checked','matched','changes','missing','held','skipped',
  'iteration','concealed','trailing','warnings','dateSystem','names','hidden','tables','pivots',
  'charts','shapes','pictures','rules','validations','controls','links'];
const roundTrip=['exportChanges','exportNotes','exportHeld'];
function clean(raw){
  if(['Open failed','Read failed','Check unavailable'].includes(raw.failed))return {failed:raw.failed};
  const data={};
  for(const key of raw.failed==='Export failed'?numericKeys:[...numericKeys,...roundTrip]){
    if(!Number.isSafeInteger(raw[key])||raw[key]<0)return {failed:'Check unavailable'};
    data[key]=raw[key];
  }
  if(raw.failed==='Export failed')data.failed=raw.failed;
  return data;
}
function classify(row){
  if(row.failed)return ['Failed',row.failed];
  if(row.changes)return ['Review','Changed answers'];
  if(row.exportChanges)return ['Review','XLSX differences'];
  if(row.held||row.exportHeld)return ['Review','Pending results'];
  if(row.missing||row.skipped)return ['Review','Incomplete check'];
  if(row.links)return ['Review','Workbook links'];
  if(row.warnings||row.exportNotes)return ['Review','File notices'];
  if(row.iteration)return ['Review','Iteration'];
  return row.formulas?['Matched','Checks passed']:['No formulas','No formulas'];
}
async function checkFile(browser,filename){
  const format=path.extname(filename).slice(1).toLowerCase();
  if(!['xlsx','xlsm','xltx','xltm'].includes(format))return {failed:'Unsupported type'};
  try{
    const info=fs.statSync(filename);
    if(!info.isFile())return {failed:'Not a file'};
    if(info.size>limit)return {failed:'Over 64 MiB'};
    if(!info.size)return {failed:'Empty file'};
  }catch{return {failed:'Read failed'}}
  try{
    const row=await withPage(browser,async p=>{
      await p.evaluate(()=>{
        const input=document.createElement('input');
        input.id='audit-input';input.type='file';input.hidden=true;
        document.body.append(input);
      });
      await p.locator('#audit-input').setInputFiles(path.resolve(filename));
      return p.evaluate(inspectInput,format);
    });
    return clean(row);
  }catch{return {failed:'Check unavailable'}}
}
async function reportFiles(browser,report){
  // Use a separate, clean profile for generation. No source workbook, import
  // history or script from an input file is available in this context.
  return withPage(browser,async p=>{
    await p.evaluate(w=>loadBook(w),buildReport(report));
    await inspectSummary(p,report);
    const data=await p.evaluate(async()=>{
      const native=serializeBook(),excel=toBase64(excelBytes());
      const html=await portableFile({database:false,macros:false,queries:false}).text();
      loadBook(fromExcel(fromBase64(excel),'Workbook checks',true));
      const incoming=importChecks.get(book);
      if(!incoming||!incoming.checked||incoming.changes||incoming.skipped||incoming.missing)
        throw Error('Report did not round-trip');
      return {native,excel,html};
    });
    await inspectSummary(p,report);
    return {'Checks.khartoum':data.native+'\n','Checks.xlsx':Buffer.from(data.excel,'base64'),'Checks.html':data.html};
  });
}
async function run({files,out,strict=false},log=progress){
  if(out&&fs.existsSync(out))throw Error('Destination exists');
  const appSha256=createHash('sha256').update(fs.readFileSync(app)).digest('hex');
  const browser=await chromium.launch({executablePath:process.env.CHROME});
  try{
    const rows=[];
    for(const [i,file] of files.entries()){
      const data=await checkFile(browser,file);
      const [state,reason]=classify(data);
      const id='File '+String(i+1).padStart(3,'0');
      log(id+'   '+state+'   '+reason);
      rows.push({id,state,reason,...data});
    }
    const report={version:1,appSha256,files:rows};
    if(out){
      const contents=await reportFiles(browser,report);
      contents['Checks.json']=JSON.stringify(report,null,2)+'\n';
      fs.mkdirSync(out,{mode:0o700});
      for(const [name,data] of Object.entries(contents))
        fs.writeFileSync(path.join(out,name),data,{flag:'wx',mode:0o600});
    }
    const code=rows.some(r=>r.failed)?1:strict&&rows.some(r=>r.state==='Review')?2:0;
    return {report,code};
  }finally{await browser.close()}
}
async function main(){
  let args;
  try{args=options(process.argv.slice(2))}catch{process.stderr.write(usage);process.exitCode=1;return}
  if(args.help){process.stdout.write(usage);return}
  if(args.out&&fs.existsSync(args.out)){
    progress('Choose a new output directory. Existing files will be left alone.');process.exitCode=1;return;
  }
  const {code,report}=await run(args);
  process.stdout.write(JSON.stringify(report,null,2)+'\n');
  process.exitCode=code;
}
if(require.main===module)main().catch(()=>{
  progress('Could not complete the audit. Check the local Chromium installation, worksheet build and output directory.');
  process.exitCode=1;
});
module.exports={run,options,classify,checkFile};
