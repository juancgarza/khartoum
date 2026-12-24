"use strict";
// The editable source is retained separately so a spill never overwrites formula text.
let model;
function inputText(text) {
  if (text.startsWith("@")) return "=" + text.slice(1).replaceAll("...", ":");
  if (/^\+[A-Za-z$(]/.test(text)) return "=" + text.slice(1);
  return text;
}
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
function freshModel() {
  const m = new Iron.Model(book.name, "en", "UTC", "en");
  try {
    m.pauseEvaluation();
    // Reserve tab names before binding any cross-sheet expressions.
    for (let i = 0; i < book.sheets.length; i++) {
      const name = book.sheets[i].name;
      validateName(name);
      if (i) m.newSheet();
      if (m.getWorksheetsProperties()[i].name !== name) m.renameSheet(i, name);
    }
    for (const item of book.names || []){
      installAdapters(m,'='+item.formula);
      m.newDefinedName(item.name, item.scope, item.formula);
    }
    book.sheets.forEach((s, i) => {
      if (s.rows.length > maxRows || s.rows.some((r) => r.length > maxCols))
        throw Error("Limit: 1,048,576 rows and 16,384 columns per tab");
      for(const item of s.rules||[]) m.addConditionalFormatting(i,selectionAddress(item.range),item.rule);
      s.rows.forEach((row, y) =>
        row.forEach((v, x) => {
          if (v != null && v !== ""){
            installAdapters(m,String(v));
            m.setUserInput(i, y + 1, x + 1, inputText(String(v)));
          }
        }),
      );
    });
    m.resumeEvaluation();
    m.evaluate();
    m.setSelectedSheet(book.index);
    m.flushSendQueue();
    return m;
  } catch (e) {
    m.free();
    throw Error(e.message || String(e));
  }
}
function position(addr) {
  const m = /^([A-Z]+)([1-9]\d*)$/.exec(addr);
  if (!m) throw Error("Invalid cell " + addr);
  return [
    [...m[1]].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1,
    Number(m[2]) - 1,
  ];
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
function shiftGrid(axis,remove,count=1){
  const horizontal=axis==="column",[l,t]=rect(),index=horizontal?l:t,s=current();
  const last=index+count,limit=horizontal?maxCols:maxRows;
  if(!Number.isInteger(count)||count<1||last>limit)throw Error('Invalid row or column count.');
  if(s.query&&index<(horizontal?s.query.width:s.query.height))throw Error('Unlink the query in Data before moving rows or columns inside its result.');
  if(s.filter||s.filters?.length)throw Error('Clear the filter before moving rows or columns.');
  const shift=n=>n<index?n:remove?n<last?null:n-count:n+count;
  const shiftedRange=range=>{
    const copy=range.slice(),i=horizontal?0:1,j=i+2;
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
  const convert=(x,y)=>{
    const n=shift(horizontal?x:y);
    if(n===null)return null;
    if(n>=limit)throw Error('This would push cells outside the worksheet.');
    return horizontal?[n,y]:[x,n];
  };
  const method=(remove?'delete':'insert')+(horizontal?'Columns':'Rows');
  change(()=>{
    const newSheet={rows:[]};
    for(const [x,y,v] of entries(s)){
      const p=convert(x,y);if(p)put(newSheet,...p,v);
    }
    model[method](book.index,index+1,count);
    s.rows=newSheet.rows;
    for(const key of ['styles','notes','links']){
      if(!s[key])continue;
      const dest={};
      for(const [addr,v] of Object.entries(s[key])){
        const p=convert(...position(addr));if(p)dest[ref(...p)]=v;
      }
      s[key]=dest;
    }
    const dimensions=horizontal?'widths':'heights',hidden=horizontal?'hiddenCols':'hiddenRows',fixed=horizontal?'freezeCols':'freezeRows';
    if(s[dimensions])s[dimensions]=Object.fromEntries(Object.entries(s[dimensions]).map(([k,v])=>[shift(+k),v]).filter(([k])=>k!=null&&k<limit));
    if(s[hidden])s[hidden]=s[hidden].map(shift).filter(k=>k!=null&&k<limit);
    if(!horizontal&&s.freeze){s.freezeRows=1;delete s.freeze}
    if(s[fixed]>index)s[fixed]=remove?Math.max(index,s[fixed]-count):s[fixed]+count;
    if(s.merges)s.merges=s.merges.map(shiftedRange).filter(m=>m&&(m[2]>m[0]||m[3]>m[1]));
    for(const key of ['rules','validations','tables']){
      if(s[key])s[key]=s[key].map(item=>({...item,range:shiftedRange(item.range)})).filter(item=>item.range);
    }
    const adjustChart=p=>{
      const range=shiftedRange([p.l,p.t,p.r,p.d]);
      if(!range)return null;
      if(p.fields&&horizontal!==p.byRow){
        const base=horizontal?p.l:p.t;
        const shifted=p.fields.map(n=>shift(n+base));
        if(shifted[0]===null&&p.category)p.category=false;
        p.fields=shifted.filter(n=>n!=null).map(n=>n-range[horizontal?0:1]);
      }
      [p.l,p.t,p.r,p.d]=range;
      if(Number.isInteger(p.x)&&Number.isInteger(p.y))[p.x,p.y]=convert(p.x,p.y)||[p.l,p.d+1];
      return validChartShape(p)?p:null;
    };
    if(s.plots)s.plots=s.plots.map(adjustChart).filter(Boolean);
    adjustQueryParams(book.index,s.name,shiftedRange);
    for(const tab of book.sheets){
      if(tab.pivot?.sheet===s.name){
        const pivot=tab.pivot;
        pivot.range=shiftedRange(pivot.range);
        if(horizontal)for(const k of ['row','column','measure','filter'])if(pivot[k]>=0)pivot[k]=shift(pivot[k]);
        if(!pivot.range||['row','column','measure','filter'].some(k=>pivot[k]===null))delete tab.pivot;
      }
      for(const rule of tab.validations||[]){
        if(rule.kind!=='range')continue;
        const src=sourceArea(rule.source,book.sheets.indexOf(tab));
        if(src.i!==book.index)continue;
        const bounds=shiftedRange(src.range);
        if(!bounds)throw Error('Remove the dependent dropdown before deleting its source.');
        rule.source=sheetPrefix(s.name)+selectionAddress(bounds);
      }
    }
    a={x:l,y:t};b={...a};
    refreshFormulas();
  });
}
function autoFill() {
  const area = {
    sheet: book.index,
    row: a.y + 1,
    column: a.x + 1,
    width: 1,
    height: 1,
  };
  if (b.y > a.y) model.autoFillRows(area, b.y + 1);
  if (b.x > a.x)
    model.autoFillColumns({ ...area, height: b.y - a.y + 1 }, b.x + 1);
  each((x, y) => set(x, y, readSource(model, book.index, y + 1, x + 1)));
}
function colorRGB(value) {
  const ctx = document.createElement("canvas").getContext("2d");
  ctx.fillStyle = value;
  return ctx.fillStyle;
}
function writeStyles(m, s, i) {
  for (const [addr, st] of Object.entries(s.styles)) {
    const [x, y] = position(addr),
      area = { sheet: i, row: y + 1, column: x + 1, width: 1, height: 1 };
    const fmt=decimalFormat(st);
    for (const [field, value] of Object.entries({
      "font.b": st.bold,
      "font.i": st.italic,
      "font.u": st.underline,
      "font.size": st.size,
      "font.strike":st.strike,
      "alignment.vertical":st.vertical,
      "alignment.wrap_text":st.wrap,
      "alignment.horizontal": st.align,
      num_fmt: fmt,
      "fill.color": st.bg && colorRGB(st.bg),
      "font.color": st.color && colorRGB(st.color),
    })) {
      if (value) m.updateRangeStyle(area, field, String(value));
    }
  }
  if(s.freezeRows||s.freeze)m.setFrozenRowsCount(i,s.freezeRows||1);
  if(s.freezeCols)m.setFrozenColumnsCount(i,s.freezeCols);
}
function validateWorkbook(next) {
  validateImage(next?.database);validateQueries(next);
  if (
    !next ||
    typeof next.name !== "string" ||!next.name.trim()||
    !Array.isArray(next.sheets) ||
    !next.sheets.length ||
    next.sheets.length > 128 ||
    !Number.isInteger(next.index) ||
    !next.sheets[next.index]||next.sheets[next.index].hidden
  )
    throw Error("Invalid workbook");
  if(next.macros&&(!Array.isArray(next.macros)||next.macros.some(s=>!s||typeof s.name!=='string'||typeof s.source!=='string'||s.source.length>1048576)))throw Error('Invalid saved macros');
  if(next.names&&!Array.isArray(next.names))throw Error('Invalid defined names');
  const tabs=new Set();
  for (const s of next.sheets) {
    if(!s||typeof s.name!=='string'||tabs.has(s.name.toLowerCase()))throw Error('Invalid or duplicate sheet name.');
    tabs.add(s.name.toLowerCase());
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
    validateCharts(s);
    for (const [addr, style] of Object.entries(s.styles)) {
      const [x, y] = position(addr);
      if (x >= maxCols || y >= maxRows || !style || typeof style !== "object")
        throw Error("Invalid cell styles");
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
  return next;
}
function loadBook(next,existingId=null) {
  next=validateWorkbook(decodeBook(next));
  next._id=existingId||newDocumentId();
  if(recording){recording=null;$("macro").classList.remove("recording");$("macro").innerHTML=icon("CodeXml")+"Macros"}
  change(() => {
    book = next;
    rows=400;cols=32;view.scrollTo(0,0);
    a = { x: 0, y: 0 };
    b = { ...a };
  });
  view.scrollTo(0, 0);
  clipboard=null;finder?.close();
  notice("Opened "+book.name+(book.importWarnings?.length?" · Not imported: "+book.importWarnings.join(", "):" · Undo to restore the last workbook"));
  focusGrid();
}
function openBook() {
  const input = $("upload");
  input.accept = ".xlsx,.khartoum,.html";
  input.value = "";
  input.onchange = async () => {
    const f = input.files[0];
    if (!f) return;
    try {
      if (f.size > 64 * 1024 * 1024) throw Error("Maximum input size is 64 MB");
      const next = /\.xlsx$/i.test(f.name)
        ? fromExcel(new Uint8Array(await f.arrayBuffer()), f.name.slice(0, -5))
        : /\.html$/i.test(f.name)?openPortableFile(await f.text()):JSON.parse(await f.text());
      loadBook(next);
    } catch (e) {
      notice(e.message || String(e));
    }
  };
  input.click();
}
function csvRows(text,separator=",",limit=Infinity) {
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
    edit.setSelectionRange(formula.length - 1, formula.length - 1);
  } else {
    const noArgs=builtInFunctions.get(name)?.args.length===0;
    startEdit("="+name+"("+(noArgs?")":""));
  }
}
const tips = document.createElement("div");
tips.id = "suggestions";
tips.hidden = true;
document.body.append(tips);
function suggest(input) {
  tips.hidden = true;
  if (!input.value.startsWith("=")) return;
  const before = input.value.slice(0, input.selectionStart),
    token = before.match(/(?:^|[^\w$!])([A-Za-z_][A-Za-z0-9._]*)$/);
  if (!token) return;
  const options = functionCatalog()
    .filter((f) => f.name.startsWith(token[1].toUpperCase()))
    .sort((a, b) => a.name.length - b.name.length)
    .slice(0, 7);
  if (!options.length) return;
  tips.replaceChildren();
  for (const { name, group } of options) {
    const btn = button(name, "", () => {
      input.setRangeText(
        name + "(",
        before.length - token[1].length,
        before.length,
        "end",
      );
      input.dispatchEvent(new Event("input"));
      tips.hidden = true;
      input.focus();
    });
    btn.append(name);
    const h = document.createElement("small");
    h.textContent = hintFor(name) || group;
    btn.append(h);
    btn.onpointerdown = (e) => e.preventDefault();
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
      if (e.key === "F4" && input.value.startsWith("=")) {
        e.preventDefault();
        const [next, l, r] = model.cycleReference(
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
        items[
          (i + (e.key === "ArrowUp" ? -1 : 1) + items.length) % items.length
        ].classList.add("on");
      }
    },
    true,
  );
}
let picking;
function pickReference(e, c) {
  const input = document.activeElement;
  if (
    c.tagName !== "TD" ||
    ![edit, bar].includes(input) ||
    !input.value.startsWith("=") ||
    !/[=+*/^,(:<>;&-]\s*$/.test(input.value.slice(0, input.selectionStart))
  )
    return false;
  e.preventDefault();
  picking = {
    input,
    start: input.selectionStart,
    end: input.selectionEnd,
    first: ref(columnIndex(c), rowIndex(c)),prefix:formulaHome&&book.index!==formulaHome.index?Iron.quoteName(current().name)+"!":"",
  };
  extendPick(c);
  return true;
}
function extendPick(c) {
  const { input, start, end, first } = picking,
    last = ref(columnIndex(c), rowIndex(c));
  input.setRangeText(
    picking.prefix + first + (last === first ? "" : ":" + last),
    start,
    end,
    "end",
  );
  picking.end = input.selectionEnd;
  input.dispatchEvent(new Event("input"));
  grid.querySelectorAll(".pick").forEach((n) => n.classList.remove("pick"));
  c.classList.add("pick");
}
function finishPick() {
  picking = null;
  grid.querySelectorAll(".pick").forEach((n) => n.classList.remove("pick"));
}
function installFeatures() {
  assist(edit);
  assist(bar);
  grid.addEventListener("pointerover", (e) => {
    const c = e.target.closest("td");
    if (picking && c) extendPick(c);
  });
  window.addEventListener("pointerup", finishPick);
  window.addEventListener("pointercancel", finishPick);
  $("fx").onclick = showFunctions;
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
    ["Row above", () => shiftGrid("row", false)],
    ["Column left", () => shiftGrid("column", false)],
    ["Delete row", () => shiftGrid("row", true)],
    ["Delete column", () => shiftGrid("column", true)],
    ["Chart…", () => chartDialog(), "ChartColumn"],
    ["Checkbox",()=>setValidation({kind:"checkbox",allowBlank:true,range:rect()})],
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
    ...(s.freeze||s.freezeCols||s.freezeRows?[['Unfreeze panes',()=>freezePanes(0,0)]]:[]),
    ['Freeze top row',()=>freezePanes(0,1)],['Freeze first column',()=>freezePanes(1,0)],
    ['Freeze above and left of '+ref(a.x,a.y),()=>freezePanes(a.x,a.y)],
    [s.hideGrid?'Show gridlines':'Hide gridlines',()=>change(()=>s.hideGrid=!s.hideGrid,true)],
    ['Column width…',()=>chooseSize('x')],['Row height…',()=>chooseSize('y')],
    ['Fit selected columns',()=>autoSize('x')],['Fit selected rows',()=>autoSize('y')],
    ['Reset column widths',()=>change(()=>delete s.widths,true)],['Reset row heights',()=>change(()=>delete s.heights,true)],
    ['Show all rows and columns',()=>change(()=>{delete s.hiddenCols;delete s.hiddenRows},true)],
    ['Number format…',()=>numberMenu(el)],
    [s.charts?'Hide budget charts':'Show budget charts',()=>change(()=>s.charts=!s.charts,true)],
    ...(s.plots?.length?[[s.hidePlots?'Show inserted charts':'Hide inserted charts',()=>change(()=>s.hidePlots=!s.hidePlots,true)],['Manage charts…',manageCharts]]:[]),
    [s.showFormulas?'Show results':'Show formulas',toggleFormulaDisplay],
    ['Inspect cell…',inspectFormula],['Keyboard shortcuts',showShortcuts]
  ]);
}
function copyArea(l, t, r, d) {
  model.setSelectedSheet(book.index);
  model.setSelectedCell(t + 1, l + 1);
  model.setSelectedRange(t + 1, l + 1, d + 1, r + 1);
  const clip = model.copyToClipboard();
  clip.styles = seq(d - t + 1).map((j) =>
    seq(r - l + 1).map((i) => structuredClone(styleAt(l + i, t + j))),
  );
  return clip;
}
function pasteArea(clip, x, y) {
  if (y + clip.styles.length > maxRows || x + clip.styles[0].length > maxCols)
    throw Error("Outside the worksheet");
  model.setSelectedSheet(book.index);
  model.setSelectedCell(y + 1, x + 1);
  model.pasteFromClipboard(clip.sheet, clip.range, clip.data, false);
  clip.styles.forEach((row, j) =>
    row.forEach((st, i) => {
      set(x + i, y + j, readSource(model, book.index, y + j + 1, x + i + 1));
      duplicateStyle(x+i,y+j,st);
    }),
  );
}
let clipboard;

const sheetPrefix = (name) => "'" + name.replaceAll("'", "''") + "'!";
const absolute = (x, y) => "$" + col(x) + "$" + (y + 1);
function defineName() {
  const [l, t, r, d] = rect();
  const formula =
    sheetPrefix(current().name) +
    absolute(l, t) +
    (l === r && t === d ? "" : ":" + absolute(r, d));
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
  const options = [["Name selection…",defineName],["Manage names…",manageNames],["New reusable function…",()=>editDefinedName(null,true)]];
  for (const item of book.names || []) {
    if (item.scope != null) continue;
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
    options.map((v) => [v, () => writeCells(() => set(x, y, v))]),
  );
}
