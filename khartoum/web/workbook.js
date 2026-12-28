"use strict";
const calendarChoices=[['en','English'],['es','Español'],['fr','Français'],['de','Deutsch'],['it','Italiano'],['pt','Português'],['ko','Korean'],['ja','Japanese'],['zh','Chinese'],['sv','Svenska']];
const calendarLanguages=calendarChoices.map(([key])=>key);

// The editable source is retained separately so a spill never overwrites formula text.
let model;
function validateName(name) {
  if (
    !name.trim() ||
    name.length > 31 ||
    /[\\/?:*\[\]]/.test(name) ||
    /^'|'$/.test(name)
  )
    throw Error(
      "Sheet names must be 1–31 characters without / \\ ? * [ ] : or outer apostrophes.",
    );
}
// The editor can pause long scans. Command-line and workbook operations
// exhaust the very same iterator synchronously.
function finishWorkbookSteps(steps,calculate){
  let step=steps.next();
  while(!step.done)step=steps.next(step.value&&calculate?calculate(step.value):undefined);
  return step.value;
}
function configuredModel() {
  const m=new BloodWorkbook(book.sheets.map(s=>s.name));
  if(book.dateOrder==='DMY')m.dateOrder='DMY';
  m.calendarLanguage=book.calendarLanguage||'en';
  m.region=book.region||'en-US';
  m.date1904=!!book.date1904;
  m.compatibilityVersion=book.compatibilityVersion??2;
  configureCalculation(m);
  m.dataModel=book.dataModel;m.r1c1=!!book.r1c1;
  m.formulaLanguage=book.formulaLanguage;m.formulaSyntax=book.formulaSyntax;
  m.arrayTargets=book.sheets.map(arrayTargetMap);
  m.tables=book.sheets.map(s=>s.tables||[]);
  m.merges=book.sheets.map(s=>s.merges||[]);
  m.pivots=book.sheets.map(sheetPivots);
  m.whatIf=book.sheets.map(s=>s.whatIf||[]);
  const normal=normalDefinition().format;
  m.layouts=book.sheets.map(({widths,rowStyles,columnStyles,protection,excelGrid})=>({widths,rowStyles,columnStyles,protection,normal,excelGrid}));
  m.styles=book.sheets.map(s=>s.styles||{});
  m.pictures=book.sheets.map(s=>s.pictures);
  m.responses=serviceBindings(book);
  m.textFiles=book.textFiles;
  m.savedPrices=book.savedPrices;
  m.imageSources=[...(book.imageSources||[]),...[...(pictureFailures.get(book)||[])].map(source=>({source,key:'-'}))];
  m.readings=book.sheets.map(s=>s.readings||{});
  m.rewriteAuxiliary=transform=>rewriteBook(transform,auxiliaryFormulas(true));
  m.hiddenRows=book.sheets.map(s=>hiddenAxis(s,'y')||[]);
  if(book.sheets.some(s=>activeFilters(s).length))m.computeFilters=filteredWorkbookRows;
  for(const item of book.names||[]){
    installAdapters(m,'='+item.formula);
    m.newDefinedName(item.name,item.scope,item.formula,item.hidden,item.comment);
    if(item.databaseBuiltin)m.names.at(-1).databaseBuiltin=true;
  }
  bindAdvancedNames(m);
  book.sheets.forEach((s,i)=>{
    validateName(s.name);
    if(s.rows.length>maxRows)throw Error("Limit: 1,048,576 rows per tab");
    for(const [x,y,v] of entries(s)){
      if(x>=maxCols)throw Error("Limit: 16,384 columns per tab");
      installAdapters(m,v);
      m.setUserInput(i,y+1,x+1,inputText(v));
    }
  });
  return m;
}
function freshModel(deferred=null,now=null,replay=null) {
  const m=configuredModel();
  if(book.pendingResults){
    restoreDeferred(m,book.pendingResults);
    delete book.pendingResults;
  }else if(deferred&&m.calculationMode!=='auto')deferCalculation(m,deferred.prev,book.index,deferred.delta);
  else if(now!=null)m.calculate(now,replay);
  else m.evaluate();
  return finishImportedRows(m);
}
function finishImportedRows(m){
  // SpreadsheetML uses one hidden flag for both manual hides and filters.
  // Release only the hidden rows explained by a supported filter.
  for(const [i,s] of book.sheets.entries())if(importedVisibility.delete(s)){
    s.hiddenRows=(s.hiddenRows||[]).filter(y=>!m.filteredRows[i].has(y));
    m.hiddenRows[i]=hiddenAxis(s,'y')||[];
  }
  return m;
}
function readSource(m, i, y, x) {
  const array = m.getCellArrayStructure(i, y, x);
  if (array.DynamicChild || array.ArrayChild) return "";
  return m.getCellContent(i, y, x);
}
function refreshFormulas() {
  book.names = definedByUser();
  book.sheets.forEach((s, i) =>
    s.rows.forEach((row, y) =>
      row.forEach((v, x) => {
        if (v && /^[=+@]/.test(v)) row[x] = readSource(model, i, y + 1, x + 1);
      }),
    ),
  );
}
// Update the same structural coordinates across text, formulas and presentation.
function shiftGrid(axis,remove,count=1,partial=false){
  requireUnprotected(current());
  const horizontal=axis==="column",[l,t]=rect(),index=horizontal?l:t,s=current();
  const last=index+count,limit=horizontal?maxCols:maxRows;
  if(!Number.isInteger(count)||count<1||last>limit)throw Error('Invalid row or column count.');
  const span=partial?cellShiftSpan(horizontal,rect(),remove):null;
  if(!span&&s.query&&index<(horizontal?s.query.width:s.query.height))throw Error('Unlink the query in Data before moving rows or columns inside its result.');
  if(activeFilters(s).length)throw Error('Clear the filter before moving rows or columns.');
  const shift=n=>n<index?n:remove?n<last?null:n-count:n+count;
  const shiftedRange=range=>{
    const copy=range.slice(),i=horizontal?0:1,j=i+2;
    if(span&&!span.contains(range))return copy;
    if(copy[i]===0&&copy[j]===limit-1)return copy;
    if(!remove){
      copy[i]=shift(copy[i]);copy[j]=shift(copy[j]);
      if(copy[j]>=limit)throw Error('This would push a range outside the worksheet.');
    }else{
      if(copy[i]>=index&&copy[j]<last)return null;
      copy[i]=shift(copy[i])??index;
      copy[j]=shift(copy[j])??index-1;
    }
    return copy;
  };
  const shiftBoundary=n=>remove?Math.max(index,n-count):n+count;
  change(()=>{
    applyGridShift({horizontal,index,last,count,remove,shift,shiftedRange,shiftBoundary,span});
    a={x:l,y:t};b={...a};
  });
}
// A single edit and a set of noncontiguous subtotal rows share all the
// coordinate maintenance. The caller supplies the index and interval maps.
function applyGridShift({horizontal,index,last,count,remove,shift,shiftedRange,shiftBoundary,span}){
  const s=current(),limit=horizontal?maxCols:maxRows;
  const convert=(x,y)=>{
    if(span&&!span.moves(x,y))return [x,y];
    const n=shift(horizontal?x:y);
    if(n===null)return null;
    if(n>=limit)throw Error('This would push cells outside the worksheet.');
    return horizontal?[n,y]:[x,n];
  };
  checkArrayShift(s,shiftedRange);
  shiftWorkbookSource(s,shiftedRange,span);
  shiftCustomViews(s,{horizontal,index,shift,shiftedRange,shiftBoundary,span});
  movePivotViews(s,horizontal,index,last,remove,shiftedRange,span);
  const finishTables=shiftTables(s,horizontal,index,count,remove,shift,shiftedRange,span);
  const newSheet={rows:[]};
  for(const [x,y,v] of entries(s)){
    const p=convert(x,y);if(p)put(newSheet,...p,v);
  }
  s.rows=newSheet.rows;
  for(const key of ['styles','notes','links','readings','pictures','watches','runs','threads','noteDetails','arrayTargets']){
    if(!s[key])continue;
    const dest={};
    for(const [addr,v] of Object.entries(s[key])){
      const p=convert(...position(addr));if(p)dest[ref(...p)]=v;
    }
    s[key]=dest;
  }
  if(!span){
    const dimensions=horizontal?'widths':'heights',hidden=horizontal?'hiddenCols':'hiddenRows',fixed=horizontal?'freezeCols':'freezeRows';
    const defaults=horizontal?'columnStyles':'rowStyles';
    if(s[defaults])s[defaults]=Object.fromEntries(Object.entries(s[defaults]).map(([k,v])=>[shift(+k),v]).filter(([k])=>k!=null&&k<limit));
    if(s[dimensions])s[dimensions]=Object.fromEntries(Object.entries(s[dimensions]).map(([k,v])=>[shift(+k),v]).filter(([k])=>k!=null&&k<limit));
    if(s[hidden])s[hidden]=s[hidden].map(shift).filter(k=>k!=null&&k<limit);
    if(!horizontal&&s.freeze){s.freezeRows=1;delete s.freeze}
    if(s[fixed]>index)s[fixed]=shiftBoundary(s[fixed]);
    if(s.outline)shiftOutline(s,horizontal,shiftedRange);
    if(s.page)shiftPage(s.page,horizontal,shiftedRange,shift);
  }else if(s.page?.areas)s.page.areas=s.page.areas.map(shiftedRange).filter(Boolean);
  if(s.merges)s.merges=s.merges.map(shiftedRange).filter(m=>m&&(m[2]>m[0]||m[3]>m[1]));
  if(s.autoFilter)s.autoFilter=shiftedRange(s.autoFilter);
  for(const o of [s,...(s.tables||[])])shiftSortState(o,shiftedRange,horizontal);
  shiftCellRules(s,span,shiftedRange);
  const adjustChart=(tab,p)=>{
    if(tab===s&&Number.isInteger(p.x)&&Number.isInteger(p.y))[p.x,p.y]=convert(p.x,p.y)||[p.x,p.y];
    if(chartSource(tab,p)!==s)return p;
    if(p.pairs)return shiftChartVectors(p,shiftedRange,convert);
    if(p.labelRange)p.labelRange=shiftedRange(p.labelRange)||undefined;
    if(span&&!span.contains([p.l,p.t,p.r,p.d]))return p;
    const range=shiftedRange([p.l,p.t,p.r,p.d]);
    if(!range)return null;
    if(horizontal===p.byRow&&p.modern)shiftChartPoints(p,range,shift);
    if(p.categoryLevels&&horizontal!==p.byRow){
      const base=(horizontal?p.l:p.t)+(p.fields?.[0]||0);
      const labels=shiftedRange(horizontal?[base,p.t,base+p.categoryLevels-1,p.d]:[p.l,base,p.r,base+p.categoryLevels-1]);
      if(!labels)return null;
      const levels=1+(horizontal?labels[2]-labels[0]:labels[3]-labels[1]);
      if(levels>8)return null;
      if(p.fields){
        const dims=horizontal?0:1;
        const values=p.fields.slice(p.categoryLevels).map(i=>shift(i+(horizontal?p.l:p.t))).filter(i=>i!=null);
        p.fields=[...seq(levels).map(i=>labels[dims]+i),...values].map(i=>i-range[dims]);
      }
      if(levels>1)p.categoryLevels=levels;else delete p.categoryLevels;
    }else if(p.fields&&horizontal!==p.byRow){
      const base=horizontal?p.l:p.t;
      const shifted=p.fields.map(n=>shift(n+base));
      if(shifted[0]===null&&p.category)p.category=false;
      p.fields=shifted.filter(n=>n!=null).map(n=>n-range[horizontal?0:1]);
    }
    [p.l,p.t,p.r,p.d]=range;
    return validChartShape(p)?p:null;
  };
  for(const item of [...(s.drawings||[]),...(s.shapes||[]),...(s.controls||[]),...(s.slicers||[])]){
    const [x,y]=convert(item.x,item.y)||(horizontal?[index,item.y]:[item.x,index]);
    item.x=x;item.y=y;
  }
  for(const tab of book.sheets)if(tab.plots)tab.plots=tab.plots.map(p=>adjustChart(tab,p)).filter(Boolean);
  adjustQueryParams(book.index,s.name,shiftedRange);
  for(const tab of book.sheets){
    if(tab.pivot?.sheet===s.name){
      const pivot=tab.pivot;
      pivot.range=shiftedRange(pivot.range);
      if(horizontal&&pivot.range&&(!span||span.contains(pivot.range)))for(const k of ['row','column','measure','filter'])if(pivot[k]>=0)pivot[k]=shift(pivot[k]);
      if(!pivot.range||['row','column','measure','filter'].some(k=>pivot[k]===null))delete tab.pivot;
    }
  }
  shiftSparkCells(s,convert);
  shiftReferences(book.index,horizontal,shiftedRange);
  repairSparkGroups();
  moveWhatIf(s,horizontal,index,last,remove,shiftedRange,convert,span);
  shiftIterationSeeds(s,convert);
  finishTables();
}
function autoFill() {
  const text=raw(a.x,a.y);
  each((x,y)=>set(x,y,translated(text,x-a.x,y-a.y)));
}
function colorRGB(value) {
  const ctx = document.createElement("canvas").getContext("2d");
  ctx.fillStyle = value;
  return ctx.fillStyle;
}
function validateWorkbook(next) {
  validateImage(next?.database);validateQueries(next);
  if (
    !next ||
    typeof next.name !== "string" ||!next.name.trim()||
    !Array.isArray(next.sheets) ||
    !next.sheets.length ||
    next.sheets.length > maxSheets ||
    !Number.isInteger(next.index) ||
    !next.sheets[next.index]||next.sheets[next.index].hidden
  )
    throw Error("Invalid workbook");
  if(next.selectedSheets&&!groupedSheets(next).length)delete next.selectedSheets;
  if(next.importWarnings!=null&&(!Array.isArray(next.importWarnings)||next.importWarnings.some(w=>typeof w!=="string")))throw Error("Invalid import notes.");
  if(next.importKind!=null&&(typeof next.importKind!=="string"||!officeFile("."+next.importKind)))throw Error("Invalid import format.");
  if(next.macros&&(!Array.isArray(next.macros)||next.macros.some(s=>!s||typeof s.name!=='string'||typeof s.source!=='string'||s.source.length>1048576)))throw Error('Invalid saved macros');
  if(next.names&&(!Array.isArray(next.names)||next.names.some(item=>!item||typeof item.name!=='string'||typeof item.formula!=='string'||
    item.comment!=null&&(typeof item.comment!=='string'||item.comment.length>32767)||
    item.scope!=null&&(!Number.isInteger(item.scope)||!next.sheets[item.scope]))))throw Error('Invalid defined names');
  if(next.compatibilityVersion!=null&&![1,2].includes(next.compatibilityVersion))throw Error('Invalid Excel compatibility version.');
  if(next.warnBelowVersion!=null&&(![1,2].includes(next.warnBelowVersion)||next.warnBelowVersion>(next.compatibilityVersion??2)))throw Error('Invalid compatibility warning.');
  if(next.date1904!=null&&typeof next.date1904!=='boolean')throw Error('Invalid workbook date system.');
  if(next.formulaLanguage!=null&&!formulaLanguages.some(([code])=>code===next.formulaLanguage))throw Error('Invalid formula language.');
  if(next.formulaSyntax!=null&&!formulaSyntaxes.some(([code])=>code===next.formulaSyntax))throw Error('Invalid formula separators.');
  if(next.region!=null&&!formulaRegions.some(([code])=>code===next.region))throw Error('Invalid formula region.');
  if(next.calendarLanguage!=null&&!calendarLanguages.includes(next.calendarLanguage))throw Error('Invalid calendar language.');
  if(next.dateOrder!=null&&!['MDY','DMY'].includes(next.dateOrder))throw Error('Invalid date order.');
  const tabs=new Set();
  for(const s of next.sheets)if(s?.tables!=null&&!Array.isArray(s.tables))throw Error('Invalid worksheet tables.');
  for (const s of next.sheets) {
    if(!s||typeof s.name!=='string'||tabs.has(s.name.toLowerCase()))throw Error('Invalid or duplicate sheet name.');
    tabs.add(s.name.toLowerCase());
    for(const t of s.tables||[])validateTable(s,t,next);
    validateSheetMetadata(s);
    validateName(s.name);
    if (
      !Array.isArray(s.rows) || s.rows.length>maxRows ||
      s.rows.some(
        (r) =>
          !Array.isArray(r) ||r.length>maxCols||
          r.some((v) => v !== null && typeof v !== "string"),
      )
    )
      throw Error("Invalid sheet data");
    if (!s.styles || typeof s.styles !== "object")
      throw Error("Invalid sheet styles");
    validateCharts(s);validateObjects(s);validateShapes(s);
    if(s.plots?.some(p=>p.sheet&&!chartSource(s,p,next)))throw Error('Unknown sheet in a chart.');
    validateSparks(s);
    validateReadings(s);validateTextRuns(s);
    validatePage(s);validateOutline(s);validateProtection(s);checkWorkbookSource(s);
    validateWhatIf(s);
    for (const [addr, style] of Object.entries(s.styles)) {
      const [x, y] = position(addr);
      if (x >= maxCols || y >= maxRows || !style || typeof style !== "object")
        throw Error("Invalid cell styles");
      if(style.checkbox!=null&&typeof style.checkbox!=="boolean")throw Error("Invalid checkbox style.");
      if (
        style.choices &&
        (!Array.isArray(style.choices) ||
          style.choices.some((v) => typeof v !== "string"))
      )
        throw Error("Invalid dropdown");
      for (const k of ["bg", "color"])
        if (style[k] && !/^(#[a-f0-9]{3,8}|white|black)$/i.test(style[k]))
          throw Error("Invalid color");
    }
  }
  checkChartPages(next.sheets);
  validateSlicers(next);
  checkModel(next);
  validatePictures(next);
  validateResponses(next);checkPrices(next);checkTextFiles(next);
  validateTransforms(next);
  validateCalculation(next);validateCustomViews(next);validateStyleCatalog(next);
  validateReview(next);
  for(const s of next.sheets)validateAuditSettings(s);
  return next;
}
function loadBook(next,existingId=null) {
  next=validateWorkbook(decodeBook(next));
  stopPainter();
  next._id=existingId||newDocumentId();
  if(recording){recording=null;$("macro").classList.remove("recording");$("macro").innerHTML=icon("CodeXml")+"Macros"}
  change(() => {
    book = next;
    rows=400;cols=32;view.scrollTo(0,0);
    a = initialGridPoint(current());
    b = { ...a };
  });
  if(!current().split)view.scrollTo(0, 0);
  clipboard=null;finder?.close();
  const comparison=checkImportedResults();
  const prices=book.savedPrices?.length?" · Includes saved prices from Excel":"";
  const grouped=groupedSheets().length;
  const alert=grouped?' · Editing '+grouped+' sheets together':'';
  const text=book.textFiles?.length?' · '+book.textFiles.length+' text source(s) attached':'';
  notice("Opened "+book.name+alert+prices+text+comparison+(book.importWarnings?.length||comparison?" · "+(book.importWarnings?.includes("VBA macros")?"VBA omitted · ":"")+"See File → Workbook import":" · Undo to restore the last workbook"));
  focusGrid();
}
function openBook() {
  const input = $("upload");
  input.accept = workbookPicker;
  input.value = "";
  input.onchange = async () => {
    const f = input.files[0];
    if (!f) return;
    try {
      if (f.size > 64 * 1024 * 1024) throw Error("Maximum input size is 64 MB");
      const next = officeFile(f.name)
        ? await convertPickedFile(f.name,new Uint8Array(await f.arrayBuffer()))
        : /\.html$/i.test(f.name)?openPortableFile(await f.text()):JSON.parse(await f.text());
      loadBook(next);
    } catch (e) {
      notice(e.message || String(e));
    }
  };
  input.click();
}
function csvRows(text,separator=",",limit=Infinity,multiline=true) {
  const rows = [];
  let cells=0;
  function fieldEnd(){
    if(++cells>limit)throw Error("Delimited file exceeds "+limit.toLocaleString()+" cells.");
    row.push(field);field="";
  }
  let row = [],
    field = "",
    quoted = false;
  text = text.replace(/^\ufeff/, "");
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if(!multiline&&(c==='\r'||c==='\n'))quoted=false;
    if (c === '"' && quoted && text[i + 1] === '"') {
      field += '"';
      i++;
    } else if (c === '"' && (quoted || !field)) quoted = !quoted;
    else if (!quoted && c === separator) {
      fieldEnd();
    } else if (!quoted && (c === "\r" || c === "\n")) {
      fieldEnd();
      rows.push(row);
      row = [];
      field = "";
      if (c === "\r" && text[i + 1] === "\n") i++;
    } else field += c;
  }
  if (quoted) throw Error("CSV contains an unclosed quote");
  if (row.length || field || !rows.length) {
    fieldEnd();
    rows.push(row);
  }
  return rows;
}
function csvDownload() {
  const content = delimited(",",false);
  download(current().name + ".csv", content, "text/csv;charset=utf-8");
}

// Example data is editable. Results in column F are real formulas.
const examples = [
  ["SUM", "=SUM(B2:B5)"],
  ["SUMIF", '=SUMIF(A2:A5,"Feed",B2:B5)'],
  ["SUMIFS", '=SUMIFS(B2:B5,A2:A5,"Feed",C2:C5,">1")'],
  ["COUNTIF", '=COUNTIF(B2:B5,">20")'],
  ["AVERAGEIF", '=AVERAGEIF(A2:A5,"Feed",B2:B5)'],
  ["SUMPRODUCT", "=SUMPRODUCT(B2:B5,C2:C5)"],
  ["IF", '=IF(B2>=10,"Order","OK")'],
  ["IFERROR", '=IFERROR(1/0,"No price")'],
  ["XLOOKUP", '=XLOOKUP("Vet",A2:A5,B2:B5)'],
  ["VLOOKUP", '=VLOOKUP("Vet",A2:B5,2,FALSE)'],
  ["INDEX + MATCH", '=INDEX(C2:C5,MATCH("Vet",A2:A5,0))'],
  ["ROUND", "=ROUND(B3/3,2)"],
  ["TEXTJOIN", '=TEXTJOIN(", ",TRUE,A2:A3)'],
  ["Date formatting", '=TEXT(DATE(2026,2,1),"yyyy-mm-dd")'],
  ["LET", "=LET(price,B2,price*C2)"],
  ["Absolute reference", "=B3*$C$2"],
  ["Monthly payment", "=PMT(0,12,1200)"],
  ["FILTER", '=FILTER(B2:B5,A2:A5="Feed")'],
  ["", ""],
  ["UNIQUE", "=UNIQUE(A2:A5)"],
  ["", ""],
  ["", ""],
  ["SEQUENCE", "=SEQUENCE(2,3)"],
  ["", ""],
];
function formulaLab() {
  const data = [
    ["Item", "Unit cost", "Quantity", "", "Function", "Result"],
    ["Feed", "10", "2"],
    ["Vet", "50", "1"],
    ["Feed", "20", "4"],
    ["Tack", "30", "3"],
  ];
  examples.forEach(([title, formula], i) => {
    const row = (data[i + 1] ??= []);
    row[4] = title;
    row[5] = formula;
  });
  const name = uniqueName("Formula lab"),
    s = sheet(name, data);
  for (let x = 0; x < 8; x++)
    s.styles[ref(x, 0)] = { bg: "#53212b", color: "#ffffff", bold: true };
  s.widths = { 0: 144, 1: 100, 2: 100, 3: 42, 4: 185, 5: 175 };
  s.freeze = true;
  add(s);
  select(5, 2);
  notice("Select a result to see its formula. Edit A2:C5 to recalculate.");
}
function uniqueName(base) {
  const taken = new Set(book.sheets.map((s) => s.name.toLowerCase()));
  base =
    base
      .replace(/[\\/?:*\[\]]/g, " ")
      .replace(/^'|'$/g, "")
      .trim()
      .slice(0, 25) || "Sheet";
  let name = base,
    i = 2;
  while (taken.has(name.toLowerCase())) name = base + " " + i++;
  return name;
}
function insertFunction(name) {
  const [l, t, r, d] = rect(),
    range = l !== r || t !== d;
  if (range) {
    if (d >= maxRows-1 || raw(l, d + 1))
      return notice("Leave a blank cell below the range.");
    const formula = "=" + name + "(" + ref(l, t) + ":" + ref(r, d) + ")";
    select(l, d + 1);
    startEdit(formula);
    edit.setSelectionRange(edit.value.length - 1, edit.value.length - 1);
  } else {
    const noArgs=builtInFunctions.get(name)?.args.length===0;
    startEdit("="+name+"("+(noArgs?")":""));
  }
}
function suggest(input) {
  tips.hidden = true;
  if (!input.value.startsWith("=")||typingText()) return;
  const before=input.value.slice(0,input.selectionStart);
  const options=formulaCompletions(before);
  if(!options.length)return;
  tips.replaceChildren();
  for(const {name,text,detail,start} of options){
    const btn=button(name,"",()=>{
      // Replace closing brackets already present to the right of the caret.
      const suffix=input.value.slice(before.length);
      const overlap=Math.min(text.match(/\]+$/)?.[0].length||0,suffix.match(/^\]+/)?.[0].length||0);
      const opening=text.endsWith('(')&&suffix.startsWith('(')?1:0;
      input.setRangeText(text,start,before.length+overlap+opening,"end");
      tips.hidden=true;
      input.dispatchEvent(new Event("input"));
      input.focus();
    });
    btn.append(element("span","",name),element("small","",detail));
    btn.onpointerdown=e=>e.preventDefault();
    tips.append(btn);
  }
  const box = input.getBoundingClientRect();
  tips.hidden = false;
  tips.style.top =
    (box.bottom + tips.offsetHeight < innerHeight
      ? box.bottom
      : Math.max(0, box.top - tips.offsetHeight)) + "px";
  tips.style.left =
    Math.max(0, Math.min(box.left, innerWidth - tips.offsetWidth - 5)) + "px";
}
function assist(input) {
  input.addEventListener("input", () => suggest(input));
  input.addEventListener("blur", () => (tips.hidden = true));
  input.addEventListener(
    "keydown",
    (e) => {
      if (e.key === "F4" && input.value.startsWith("=")&&!typingText()) {
        e.preventDefault();
        const [next, l, r] = cycleEditorReference(
          input.value,
          input.selectionStart,
          input.selectionEnd,
        );
        input.value = next;
        input.setSelectionRange(l, r);
        input.dispatchEvent(new Event("input"));
        return;
      }
      if (tips.hidden) return;
      const items = [...tips.children],
        i = items.findIndex((btn) => btn.classList.contains("on"));
      if (
        ["Tab", "ArrowUp", "ArrowDown", "Escape"].includes(e.key) ||
        (e.key === "Enter" && i >= 0)
      ) {
        e.preventDefault();
        e.stopImmediatePropagation();
        if (e.key === "Escape") {
          tips.hidden = true;
          return;
        }
        if (e.key === "Tab" || e.key === "Enter") {
          items[Math.max(0, i)].click();
          return;
        }
        items.forEach((btn) => btn.classList.remove("on"));
        const next=e.key==='ArrowUp'?(i<=0?items.length-1:i-1):(i+1)%items.length;
        items[next].classList.add("on");
        items[next].scrollIntoView({block:'nearest'});
      }
    },
    true,
  );
}
let picking;
function pickReference(e, c) {
  const input = document.activeElement;
  if (
    (columnIndex(c)<0&&rowIndex(c)<0) ||
    ![edit, bar].includes(input) ||
    !input.value.startsWith("=") || typingText() ||
    !/[=+*/^,(:<>;&-]\s*$/.test(input.value.slice(0, input.selectionStart))
  )
    return false;
  e.preventDefault();
  const x=columnIndex(c),y=rowIndex(c),axis=x<0?"y":y<0?"x":null;
  picking = {
    axis,
    input,
    start: input.selectionStart,
    end: input.selectionEnd,
    first: axis==="x"?col(x):axis==="y"?String(y+1):ref(x,y),
    span:formulaHome?.span,
    prefix:formulaHome?.span?spanPrefix(...formulaHome.span.map(i=>book.sheets[i].name)):
      formulaHome&&book.index!==formulaHome.index?quoteSheet(current().name)+"!":"",
  };
  extendPick(c);
  return true;
}
function extendPick(c) {
  const {input,start,end,first,axis,prefix}=picking;
  const x=columnIndex(c),y=rowIndex(c);
  if((x<0&&axis!=="y")||(y<0&&axis!=="x"))return;
  const last=axis==="x"?col(x):axis==="y"?String(y+1):ref(x,y);
  const label=axis?prefix+first+":"+last:
    !picking.span&&(pickedPivotReference(first,last,prefix,input.value.slice(0,start)) ||
      pickedTableReference(first,last)) || prefix + first + (last === first ? "" : ":" + last);
  input.setRangeText(
    editorReference(label),
    start,
    end,
    "end",
  );
  picking.end = input.selectionEnd;
  input.dispatchEvent(new Event("input"));
  $('paneFrame').querySelectorAll(".pick").forEach((n) => n.classList.remove("pick"));
  c.classList.add("pick");
}
function finishPick() {
  picking = null;
  $('paneFrame').querySelectorAll(".pick").forEach((n) => n.classList.remove("pick"));
}
function installFeatures() {
  assist(edit);
  assist(bar);
  grid.addEventListener("pointerover", (e) => {
    const c = e.target.closest(picking?.axis?"td,th":"td");
    if (picking && c) extendPick(c);
  });
  window.addEventListener("pointerup", finishPick);
  window.addEventListener("pointercancel", finishPick);
  $('fx').onpointerdown=e=>{if([edit,bar].includes(document.activeElement))e.preventDefault()};
  $('fx').onclick=()=>attempt(()=>guidedFunction([edit,bar].includes(document.activeElement)?document.activeElement:null));
  $('fx').title='Insert function · Shift+F3';
  $('formulaLanguage').onclick=()=>{$('library').close();formulaLanguagePanel()};
  $("libraryClose").onclick = () => $("library").close();
  $("examples").onclick = () => {
    $("library").close();
    formulaLab();
  };
  for (const [name, fn] of [
    ["Edit",editMenu],
    ["Formulas", showFunctions],
    ["Format",formatMenu],
    ["Data", dataMenu],
    ["Insert", insertMenu],
    ["View", viewMenu],
    ["Audit", auditMenu],
    ["Review", reviewMenu],
  ]) {
    const btn = button(name, "", fn);
    btn.append(name);
    if (name !== "Formulas")
      btn.insertAdjacentHTML("beforeend", icon("ChevronDown"));
    $("commands").append(btn);
  }
  document.addEventListener("keydown", (e) => {
    if (document.querySelector("dialog[open]")) return;
    if(cmdKey(e)&&!e.shiftKey&&e.key.toLowerCase()==="p"){
      e.preventDefault();menu.hidden=true;focusGrid();printDialog();return;
    }
    if ((e.ctrlKey || e.metaKey) && ["h","f"].includes(e.key.toLowerCase())&&!e.defaultPrevented) {
      e.preventDefault();
      findCells(e.key.toLowerCase()==="h");
    }
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "s") {
      e.preventDefault();
      backup();
    }
  });
}
function backup() {
  download(book.name + ".khartoum", serializeBook(), "application/json");
}
function insertMenu(el) {
  popup(el, [
    ["Insert cells…", () => shiftCellDialog(false), "Grid2X2"],
    ["Delete cells…", () => shiftCellDialog(true), "Trash2"],
    ["Row above", () => shiftGrid("row", false)],
    ["Column left", () => shiftGrid("column", false)],
    ["Delete row", () => shiftGrid("row", true)],
    ["Delete column", () => shiftGrid("column", true)],
    [tableAt()?"Table settings…":"Table…", () => tablePanel(), "Table2"],
    ["Chart…", () => chartDialog(), "ChartColumn"],
    ["New chart sheet",quickChart,"ChartNoAxesCombined"],
    ["PivotChart…", pivotChart, "ChartNoAxesCombined"],
    ...sparkCommands(),
    ["Slicer…", () => slicePanel(false), "ListFilter"],
    ["Timeline…", () => slicePanel(true), "History"],
    [current().pictures?.[ref(a.x,a.y)]?"Edit picture…":"Picture…", () => picturePanel(), "FileImage"],
    ["Checkbox",insertCheckbox,"Grid2X2Plus"],
    ["Form controls…",()=>controlPanel(),"TableProperties"],
    ["Shapes…",()=>shapePanel(),"Grid2X2Plus"],
    ["Text box…",()=>shapePanel(-1,'textBox'),"Type"],
    ["Comment…",()=>commentEditor(),"Plus"],
    ["Note…",editNote],
    ["Link…",editLink],
    ["Function…", showFunctions],
    ["Formula lab", formulaLab],
    ["New sheet", () => $("add").click()],
  ]);
}
function viewMenu(el){
  const s=current();
  popup(el,[
    ['Appearance…',appearanceDialog,'SlidersHorizontal'],
    ['Navigation…',openNavigation,'ListTree'],
    ['Status bar…',statusPanel,'Sigma'],
    [s.pageBreakPreview?'Normal view':'Page break preview',toggleBreakPreview,'SquareDashedBottom'],
    ['Custom views…',customViewsDialog,'Eye'],
    ['Formula language…',()=>formulaLanguagePanel(),'Type'],
    [book.r1c1?'Use A1 references':'Use R1C1 references',toggleR1C1,'Grid2X2'],
    [s.split?'Remove split':'Split',toggleSplit,'Grid2X2'],
    ...(s.freeze||s.freezeCols||s.freezeRows?[['Unfreeze panes',()=>freezePanes(0,0)]]:[]),
    ['Freeze top row',()=>freezePanes(0,1)],['Freeze first column',()=>freezePanes(1,0)],
    ['Freeze above and left of '+displayedAddress([a.x,a.y,a.x,a.y]),()=>freezePanes(a.x,a.y)],
    [s.hideZeros?'Show zero values':'Hide zero values',()=>change(()=>s.hideZeros=!s.hideZeros,true)],
    ['Page setup…',()=>pageDialog(),'Printer'],
    [s.hideGrid?'Show gridlines':'Hide gridlines',()=>change(()=>s.hideGrid=!s.hideGrid,true)],
    ['Column width…',()=>chooseSize('x')],['Row height…',()=>chooseSize('y')],
    ['Fit selected columns',()=>autoSize('x')],['Fit selected rows',()=>autoSize('y')],
    ['Reset column widths',()=>change(()=>delete s.widths,true)],['Reset row heights',()=>change(()=>delete s.heights,true)],
    ...(outlineVisible()?[[s.outline.hidden?'Show outline symbols':'Hide outline symbols',toggleOutlineSymbols,'PanelLeft']]:[]),
    ['Show all rows and columns',()=>change(()=>{delete s.hiddenCols;delete s.hiddenRows})],
    ['Number format…',()=>numberMenu(el)],
    [s.charts?'Hide budget charts':'Show budget charts',()=>change(()=>s.charts=!s.charts,true)],
    ...(s.plots?.length?[[s.hidePlots?'Show inserted charts':'Hide inserted charts',()=>change(()=>s.hidePlots=!s.hidePlots,true)],['Manage charts…',manageCharts]]:[]),
    [s.showFormulas?'Show results':'Show formulas',toggleFormulaDisplay],
    ['Inspect cell…',inspectFormula],['Keyboard shortcuts',showShortcuts]
  ]);
}
let clipboard;

const sheetPrefix = (name) => "'" + name.replaceAll("'", "''") + "'!";
const absolute = (x, y) => "$" + col(x) + "$" + (y + 1);
function defineName() {
  const formula = selectionNameFormula();
  ask(
    "Name selection",
    "",
    (name) => {
      model.isValidDefinedName(name, null, formula);
      change(() => {
        model.newDefinedName(name, null, formula);
        book.names = definedByUser();
      });
    },
    "Use this name in formulas anywhere in the workbook. Selection: " + formula,
    "Define",
  );
}
function namedRanges(el) {
  const options = [["Name selection…",defineName],["Manage names…",manageNames],["Create from selection…",createSelectionNames],["Paste names…",()=>pasteNameDialog()],["New reusable function…",()=>editDefinedName(null,true)]];
  for (const item of visibleNames().slice(0,24)) {
    options.push([
      item.name + " · " + item.formula,
      () => startEdit("=" + item.name),
    ]);
    options.push([
      "Remove " + item.name,
      () => change(() => (book.names = book.names.filter((n) => n !== item))),
      "Trash2",
    ]);
  }
  popup(el, options);
}
function pivot() {
  const [l, t, r, d] = rect();
  if (l === r || d <= t)
    throw Error("Select headers and data in at least two columns.");
  const source = sheetPrefix(current().name),
    categories = source + absolute(l, t + 1) + ":" + absolute(l, d);
  const range = source + absolute(r, t + 1) + ":" + absolute(r, d);
  const labels = new Set();
  for (let y = t + 1; y <= d; y++) {
    const value = valueAt(l,y);
    if (value) labels.add(value);
  }
  if (!labels.size || labels.size > 10000)
    throw Error("Select a nonempty category column with up to 10,000 groups.");
  const data = [[valueAt(l,t) || "Group", "Count", "Sum", "Average"]];
  for (const label of labels) {
    const id = "A" + (data.length + 1);
    data.push([
      /^[-+=@']/.test(label) ? "'" + label : label,
      "=COUNTIF(" + categories + "," + id + ")",
      "=SUMIF(" + categories + "," + id + "," + range + ")",
      "=IFERROR(AVERAGEIF(" + categories + "," + id + "," + range + "),0)",
    ]);
  }
  const last = data.length;
  data.push([
    "Total",
    "=SUM(B2:B" + last + ")",
    "=SUM(C2:C" + last + ")",
    "=IFERROR(AVERAGE(" + range + "),0)",
  ]);
  const s = sheet(uniqueName("Summary"), data);
  s.freeze = true;
  for (let x = 0; x < 4; x++) {
    s.styles[ref(x, 0)] = { bold: true, bg: "#53212b", color: "#ffffff" };
    s.styles[ref(x, last)] = { bold: true, bg: "#ffe6e8" };
  }
  add(s);
  notice("Summary added. Recreate it when groups change.");
}
function addDropdown() {
  ask(
    "Dropdown options",
    "",
    (v) => {
      const options = [
        ...new Set(
          v
            .split(",")
            .map((x) => x.trim())
            .filter(Boolean),
        ),
      ];
      if (!options.length || options.length > 50)
        throw Error("Use 1 to 50 comma-separated options");
      format({ choices: options });
    },
    "Enter comma-separated choices for the selected cells.",
    "Apply",
  );
}
function openDropdown(el, x, y, options) {
  select(x, y, false, false);
  popup(
    el,
    options.map((v) => [v, () => editSheets(() => set(x, y, inputText(v).startsWith('=')?"'"+v:v))]),
  );
}
