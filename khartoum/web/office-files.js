'use strict';
// OOXML is decoded directly. Older formats use the local conversion worker
// and enter the same validation and Blood calculation path.
const officeXMLFile=/\.(?:xls[xm]|xlt[xm])$/i;
const convertedFile=/\.(?:xlsb|xls|xlt|xml|ods|ots|fods)$/i;
const officeXMLPicker='.xlsx,.xlsm,.xltx,.xltm';
const workbookPicker=officeXMLPicker+',.xlsb,.xls,.xlt,.xml,.ods,.ots,.fods,.khartoum,.html';
const officeFile=name=>officeXMLFile.test(name)||convertedFile.test(name);
const officeMime=template=>'application/vnd.openxmlformats-officedocument.spreadsheetml.'+(template?'template':'sheet');
function officeCopyName(filename){
  const base=filename.replace(/\.[^.]+$/,'').trim()||'Workbook';
  return /\.(?:xlt[xm]?|ots)$/i.test(filename)?base+' 1':base;
}
async function openOfficeFile(filename,bytes,signal){
  const format=filename.split('.').at(-1).toLowerCase(),name=officeCopyName(filename);
  if(bytes.length>64*1024*1024)throw Error('Choose a file up to 64 MiB.');
  if(!officeFile(filename))throw Error('Choose an Excel or OpenDocument workbook.');
  const next=convertedFile.test(filename)?await convertOfficeFile(bytes,name,format,signal):fromExcel(bytes,name,true);
  next.importKind=format;
  if(/^(xlsm|xltm)$/.test(format)&&!next.importWarnings?.includes('VBA macros'))
    (next.importWarnings??=[]).unshift('Macro-enabled file format. Exports contain no VBA project.');
  return next;
}
function reportImport(){
  const info=panel('Workbook import','Done');
  info.dialog.classList.add('office-report');
  info.footer.replaceChildren(flexSpace(),info.ok);
  const converted=convertedFile.test('.'+book.importKind);
  const template=/^(xlt[xm]?|ots)$/.test(book.importKind);
  const kind=book.importKind?.toUpperCase()||'Workbook';
  const intro=element('div','office-summary');
  intro.append(element('b','',kind),element('strong','',book.name));
  info.content.append(intro,element('small','',template?'A new workbook was created from the template.':
    converted?'This is a local conversion. Keep the original file for unsupported features.':
    'This is a local copy. The original file stays unchanged.'));
  if(book.compatibilityVersion)info.content.append(element('small','','Compatibility Version '+book.compatibilityVersion+' · Change under Audit → Compatibility version.'));
  if(book.region)info.content.append(element('small','','Formula region · '+book.region+' · Change under Data → Date & region.'));
  const metric=importChecks.get(book);
  if(metric?.formulas){
    const view=action('Review saved results',()=>{info.dialog.close();compatibilityDialog(true)},'outline','ArrowLeftRight');
    info.content.append(group(element('small','',auditNumber(metric.changes)+' changed results at import'),flexSpace(),view));
  }
  const warnings=book.importWarnings||[];
  if(warnings.length){
    const list=element('ul','office-warnings');
    for(const item of warnings)list.append(element('li','',item));
    info.content.append(element('strong','','Omissions and conversion notes'),list);
  }
  const table=element('table','office-counts');
  const header=table.createTHead().insertRow();
  for(const label of ['Current sheets','Inputs','Formulas','Errors'])header.append(element('th','',label));
  const body=table.createTBody();
  for(const [i,s] of book.sheets.entries()){
    let formulas=0,inputs=0,errors=0;
    for(const value of model.inputs[i].values())if(value.startsWith('='))formulas++;else inputs++;
    for(const cell of model.results[i].cells.values())if(cell.type===16)errors++;
    const tr=body.insertRow();
    tr.insertCell().textContent=s.name+(s.hidden?' (hidden)':'');
    for(const v of [inputs,formulas,errors])tr.insertCell().textContent=v.toLocaleString('en-US');
    if(errors)tr.lastChild.className='has-errors';
  }
  info.content.append(table,element('small','','Counts reflect the current cells and calculation results. Formulas run in Blood. VBA and Excel 4.0 macros do not run or transfer to exports.'));
  info.open(info.ok);
}

// Excel recalculates locale-specific functions with the user's settings.
// Preserve Khartoum preferences in an optional, ignorable workbook extension.
const officeRegionNS='urn:khartoum:region:1';
function writeExcelRegion(wb){
  if(!book.dateOrder&&!book.region&&!book.calendarLanguage)return;
  const ext=excelExtension(wb,officeRegionNS);
  const node=wb.createElementNS(officeRegionNS,'kh:region');
  for(const key of ['dateOrder','calendarLanguage','region'])if(book[key])node.setAttribute(key,book[key]);
  ext.append(node);
}
function readExcelRegion(wb,next){
  const node=wb.getElementsByTagNameNS(officeRegionNS,'region')[0];
  if(!node)return;
  const region=attr(node,'region'),order=attr(node,'dateOrder'),language=attr(node,'calendarLanguage');
  if(formulaRegions.some(([id])=>id===region))next.region=region;
  if(['MDY','DMY'].includes(order))next.dateOrder=order;
  if(['en','es','fr','de','it','pt','ko','ja','zh'].includes(language))next.calendarLanguage=language;
}

const excelVersionNS='http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion';
const excelVersionURI='{D14903EA-33C4-47F7-8F05-3474C54BE107}';
function readExcelCompatibility(wb,next,warnings){
  // The extension is workbook-scoped. Its prefix can change on save.
  const ext=child(wb.documentElement,'extLst');
  const host=ext&&[...ext.children].find(n=>n.localName==='ext'&&attr(n,'uri').toUpperCase()===excelVersionURI);
  const version=host&&[...host.children].find(n=>n.localName==='version'&&n.namespaceURI===excelVersionNS);
  const set=version?+attr(version,'setVersion'):1,min=version?+attr(version,'warnBelowVersion'):0;
  if(![1,2].includes(set)||!Number.isInteger(min)||min<0||min>set)
    warnings.add('Unrecognized Excel compatibility settings. Check the text formulas under Audit → Compatibility version.');
  next.compatibilityVersion=set>=2?2:1;
  if(min===1||min===2&&set>=2)next.warnBelowVersion=min;
}
function writeExcelCompatibility(wb){
  // An absent marker means Version 1, including for older applications.
  if(book.compatibilityVersion===1&&!book.warnBelowVersion)return;
  const ext=excelExtension(wb,excelVersionURI);
  const version=wb.createElementNS(excelVersionNS,'xlwcv:version');
  version.setAttribute('setVersion',String(book.compatibilityVersion??2));
  if(book.warnBelowVersion)version.setAttribute('warnBelowVersion',String(book.warnBelowVersion));
  ext.append(version);
}
