'use strict';
// These lookups belong to this browser session. Neither a document
// snapshot nor an export contains the diagnostic copies of saved answers.
const incomingResults=new WeakMap(),importChecks=new WeakMap(),importBaselines=new WeakMap();
const importArrayBaselines=new WeakMap();
// A stored array output usually has a cached value and no <f>. Keep
// those answers apart from formula anchors. An output only belongs to
// the preceding rectangle declared in the XML, never to a nearby formula.
// Keep one active owner per column. No allocation for unstored rows.
function excelArrayAudit(audit,strings,errors){
  const columns=new Map();
  function start(area,fixed){
    const [x,y,r,d]=area,w=r-x+1,h=d-y+1;
    if(w*h<=1)return;
    const keep=w*h<=4096&&w<=250000-audit.arrayColumns;
    if(!keep){columns.clear();return}
    audit.arrayColumns+=w;
    const owner={x,y,r,d,fixed};
    for(let j=x;j<=r;j++)columns.set(j,owner);
  }
  function output(x,y,c){
    const owner=columns.get(x);
    if(!owner||y<owner.y||y>owner.d||x===owner.x&&y===owner.y)return;
    if(audit.outputs.length>=65536||audit.arrayChars>=2000000)return;
    const scalar=savedExcelScalar(c,strings,errors);
    if(!scalar||scalar[1].length>2000000-audit.arrayChars)return;
    audit.arrayChars+=scalar[1].length;
    audit.outputs.push([audit.tab,y*maxCols+x,...scalar,owner]);
  }
  return {start,output};
}
function collectExcelAnchor(audit,x,y,c,strings,errors){
  if(audit.anchors.length>=250000||audit.chars>=8000000){audit.skipped++;return}
  const scalar=savedExcelScalar(c,strings,errors);
  if(!scalar){audit.absent++;return}
  if(scalar[1].length>8000000-audit.chars){audit.skipped++;return}
  audit.chars+=scalar[1].length;
  audit.anchors.push([audit.tab,y*maxCols+x,...scalar]);
}
function sameExcelResult(type,text,cell){
  if(!cell||type!==cell.type)return false;
  if(text===cell.text)return true;
  if(type!==1)return false;
  const a=+text,b=+cell.text;
  return Number.isFinite(a)&&Number.isFinite(b)&&Math.abs(a-b)<=1e-9*Math.max(1,Math.abs(a),Math.abs(b));
}
function testReport(){
  return {formulas:0,checked:0,matched:0,held:0,missing:0,skipped:0,iteration:0,
    changes:0,hidden:0,issues:[],notes:[],counts:[]};
}
function readableOfficeCell(s,x,y){
  return s&&!s.hidden&&!concealedCell(s,x,y)&&selectableCell(s,x,y);
}
function resultChangeKind(type,saved,value){
  if(!value)return 'Empty';
  if(type===16||value.type===16)return 'Error';
  if(type!==value.type)return 'Type';
  if(type!==2)return 'Value';
  const withoutSpaces=text=>{
    let i=text.length;
    while(i&&text.charCodeAt(i-1)===32)i--;
    return text.slice(0,i);
  };
  if(withoutSpaces(saved)===withoutSpaces(value.text))return 'Trailing spaces';
  if(saved.trim()===value.text.trim())return 'Whitespace';
  return 'Text';
}
function officeChange(report,kind,s,key,before,after){
  report.changes++;
  if(!s){if(report.issues.length<500)report.issues.push({kind,before,after});return}
  const x=key%maxCols,y=Math.floor(key/maxCols);
  if(!readableOfficeCell(s,x,y)){report.hidden++;return}
  if(kind==='Trailing spaces')report.trailing=(report.trailing||0)+1;
  if(report.issues.length>=500)return;
  const shortened=v=>v==null?'':String(v).length>512?String(v).slice(0,511)+'…':String(v);
  report.issues.push({kind,sheet:s.name,cell:ref(x,y),before:shortened(before),after:shortened(after)});
}
function typedExcelText(type,value){
  if(type===2)return '"'+value+'"';
  if(type===4)return value==='TRUE'?'TRUE':'FALSE';
  return value??'Empty';
}
// Match by original sheet name and cell address, even after sheets move.
// Only the session's import report owns the references. Undo copies share
// them. Never retain a saved answer from a concealed cell for rechecking.
function compareSavedResult(report,i,key,type,saved,loops){
  const id=i*tabStride+key;
  if(model.pendingCalculation?.has(id)){report.held++;return null}
  const formula=model.inputs[i]?.get(key)?.startsWith('=');
  if(!formula&&!report.recheck){report.skipped++;return null}
  const value=model.results[i]?.cells.get(key);
  if(loops.has(id))report.iteration++;
  report.checked++;
  if(formula&&sameExcelResult(type,saved,value)){report.matched++;return true}
  const kind=!formula?'Formula lost':loops.has(id)?'Iteration':resultChangeKind(type,saved,value);
  officeChange(report,kind,book.sheets[i],key,typedExcelText(type,saved),typedExcelText(value?.type,value?.text));
  return false;
}
function checkImportedResults(){
  const audit=incomingResults.get(book);
  if(!audit)return '';
  incomingResults.delete(book);
  const report=testReport(),baseline=[];
  report.formulas=audit.anchors.length+audit.absent+audit.skipped;
  report.missing=audit.absent;report.skipped=audit.skipped;
  const loops=new Set(model.iterationReport?.members||[]);
  for(const [i,key,type,saved] of audit.anchors){
    const matched=compareSavedResult(report,i,key,type,saved,loops);
    const s=book.sheets[i];
    if(readableOfficeCell(s,key%maxCols,Math.floor(key/maxCols))&&model.inputs[i]?.get(key)?.startsWith('='))
      baseline.push([s.name,key,type,saved,matched]);
  }
  importChecks.set(book,report);
  if(baseline.length)importBaselines.set(report,baseline);
  if(audit.outputs?.length){
    const outputs=[];
    for(const [i,key,type,text,owner] of audit.outputs){
      const s=book.sheets[i];
      if(readableOfficeCell(s,owner.x,owner.y)&&readableOfficeCell(s,key%maxCols,Math.floor(key/maxCols)))
        outputs.push([s.name,key,type,text,owner]);
    }
    if(outputs.length)importArrayBaselines.set(report,outputs);
  }
  return report.changes?' · '+report.changes.toLocaleString('en-US')+' changed result'+(report.changes===1?'':'s'):'';
}
function visibleImportReport(original){
  const sheets=new Map(book.sheets.map(s=>[s.name,s]));
  const issues=original.issues.filter(item=>!item.sheet||readableOfficeCell(sheets.get(item.sheet),...position(item.cell)));
  return {...original,issues,removed:original.issues.length-issues.length};
}
function recheckImport(original=importChecks.get(book)){
  const baseline=importBaselines.get(original);
  if(!baseline)throw Error('Open the original Excel file to compare saved results.');
  const report={...testReport(),recheck:true,formulas:baseline.length,improved:0,regressed:0,unavailable:0};
  const loops=new Set(model.iterationReport?.members||[]),indices=new Map(book.sheets.map((s,i)=>[s.name,i]));
  for(const [name,key,type,saved,prior] of baseline){
    const i=indices.get(name),s=book.sheets[i];
    if(!readableOfficeCell(s,key%maxCols,Math.floor(key/maxCols))){report.unavailable++;continue}
    const now=compareSavedResult(report,i,key,type,saved,loops);
    if(prior===false&&now===true)report.improved++;
    if(prior===true&&now===false)report.regressed++;
  }
  return report;
}
function previewExcelSettings(settings){
  const original=book,active=model,priorValues=values;
  try{
    book=cloneWithSnapshots(original);
    Object.assign(book,settings);
    delete book.pendingResults;
    values=[];model=freshModel();
    return recheckImport();
  }finally{book=original;model=active;values=priorValues}
}
function officeFeatures(data){
  const sum=fn=>data.sheets.reduce((n,s)=>n+(fn(s)||0),0);
  const amount=key=>sum(s=>s[key]?.length);
  return {
    'Sheets':data.sheets.length,'Hidden sheets':sum(s=>Number(!!s.hidden)),
    'Charts':amount('plots')+sum(s=>s.charts?budgetPlotDefinitions().length:0),'Chart sheets':sum(s=>Number(!!s.chartSheet)),
    'Pictures':amount('drawings')+sum(s=>Object.keys(s.pictures||{}).length),
    'Slicers and timelines':amount('slicers'),'Tables':amount('tables'),'PivotTables':sum(s=>sheetPivots(s).length),
    'Sparkline groups':amount('sparklines'),'Shapes':amount('shapes'),'Form controls':amount('controls'),
    'Validations':amount('validations'),'Scenarios':amount('scenarios'),
    'Named cell styles':(data.cellStyles||[]).filter(f=>f.builtinId!==0).length,
    'Split sheets':sum(s=>Number(!!s.split)),'Custom views':data.customViews?.length||0,'Grouped sheets':groupedSheets(data).length,
    'Workbook refresh links':sum(s=>Number(!!s.workbookSource)),
    'Manual page breaks':sum(s=>(s.page?.rowBreaks?.length||0)+(s.page?.colBreaks?.length||0)),
    'What-if tables':amount('whatIf'),'Review threads':sum(s=>Object.keys(s.threads||{}).length),
    'Rules':amount('rules'),'Cell notes':sum(s=>Object.keys(s.notes||{}).length),
    'Macros':data.macros?.length||0,'Saved SQL queries':data.queries?.length||0,
    'Embedded databases':Number(!!data.database),'Local data models':Number(!!data.dataModel),
    'Query plans':data.transforms?.length||0,'Saved service responses':data.responses?.length||0
  };
}
function checkWorkbookFeatures(report,source,returned){
  if((source.compatibilityVersion??2)!==(returned.compatibilityVersion??2))
    officeChange(report,'Compatibility version',null,0,source.compatibilityVersion??2,returned.compatibilityVersion??2);
  const before=officeFeatures(source),after=officeFeatures(returned);
  for(const [kind,n] of Object.entries(before)){
    if(!n&&!after[kind])continue;
    report.counts.push([kind,n,after[kind]]);
    if(n!==after[kind])officeChange(report,kind,null,0,n,after[kind]);
  }
  if(source.macros?.length||source.queries?.length||source.database)
    report.notes.push('Keep a Khartoum copy for macros, saved SQL and embedded database contents.');
  if(source.sheets.some(s=>s.workbookSource))
    report.notes.push('Workbook links export local values. Choose a file in Khartoum to refresh them.');
  if(workbookLinkGroups().length)
    report.notes.push('Unresolved external references. Use Data → Workbook links to provide values before sending this workbook.');
  if(source.dataModel||source.transforms?.length)
    report.notes.push('Local data models and query plans can include Khartoum extensions. Check refresh in Excel separately.');
}
function compareExcelModels(report,original,active,next,copy){
  for(const [i,s] of original.sheets.entries()){
    if(next.sheets[i]?.name!==s.name)officeChange(report,'Sheet name',null,0,s.name,next.sheets[i]?.name);
    const inputs=active.inputs[i],reread=copy.inputs[i],cells=active.results[i].cells,after=copy.results[i]?.cells;
    for(const [key,text] of inputs){
      if(!text.startsWith('='))continue;
      report.formulas++;
      if(!reread?.get(key)?.startsWith('='))officeChange(report,'Formula lost',s,key,text,reread?.get(key));
      else if(text!==reread.get(key))officeChange(report,'Formula text',s,key,text,reread.get(key));
    }
    for(const [key,text] of reread||[])if(text.startsWith('=')&&!inputs.get(key)?.startsWith('='))
      officeChange(report,'New formula',s,key,inputs.get(key),text);
    for(const [key,cell] of cells){
      const returned=after?.get(key),id=i*tabStride+key;
      if(active.pendingCalculation?.has(id)||copy.pendingCalculation?.has(id))report.held++;
      report.checked++;
      if(sameExcelResult(cell.type,cell.text,returned))report.matched++;
      else officeChange(report,resultChangeKind(cell.type,cell.text,returned),s,key,typedExcelText(cell.type,cell.text),typedExcelText(returned?.type,returned?.text));
      const shape=c=>c?.array?.DynamicAnchor||c?.array?.ArrayAnchor;
      const oldShape=shape(cell),newShape=shape(returned);
      if((oldShape||newShape)&&String(oldShape)!==String(newShape))
        officeChange(report,'Array size',s,key,oldShape?.join(' × ')||'1',newShape?.join(' × ')||'1');
    }
    for(const [key,cell] of after||[])if(!cells.has(key))
      officeChange(report,'Added value',s,key,'',typedExcelText(cell.type,cell.text));
  }
}
// Keep the workbook, undo stack, pending calculation and view intact. Use
// the same importer and writer as the File menu and return those exact bytes.
function inspectExcelExport(){
  const original=book,active=model,priorValues=values,report=testReport(),warnings=new Set();
  try{
    let expected=active;
    if(active.pendingCalculation?.size&&original.calculation?.onSave!==false){
      book=cloneWithSnapshots(original);
      model=expected=freshModel();values=[];
      report.notes.push('The test recalculated a copy, as Excel export would. Your pending edits are still pending.');
    }
    const bytes=excelBytes(false,warnings);
    const next=validateWorkbook(decodeBook(fromExcel(bytes,original.name)));
    book=next;model=freshModel();values=[];
    report.notes.push(...warnings,...(next.importWarnings||[]));
    report.iteration=new Set(expected.iterationReport?.members||[]).size;
    checkWorkbookFeatures(report,original,next);
    compareExcelModels(report,original,expected,next,model);
    return {bytes,report};
  }finally{book=original;model=active;values=priorValues}
}
