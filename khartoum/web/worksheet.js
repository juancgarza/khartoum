"use strict";
const $ = (id) => document.getElementById(id),
  icons = ICON_DATA;
function icon(name) {
  return (
    '<svg width="17" height="17" viewBox="0 0 24 24" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" fill="none" aria-hidden="true">' +
    icons[name] +
    "</svg>"
  );
}
document
  .querySelectorAll("[data-icon]")
  .forEach((i) => (i.outerHTML = icon(i.dataset.icon)));
const engine = new WebAssembly.Instance(
  new WebAssembly.Module(
    Uint8Array.from(atob("WASM_BASE64"), (c) => c.charCodeAt(0)),
  ),
  {env:{kh_sheet_request:worksheetRequest}},
).exports;
engine.__wasm_call_ctors();
function blood(text, macro = "") {
  const enc = new TextEncoder(),
    src = enc.encode(text),
    code = enc.encode(macro);
  let cap = Math.max(4096, src.length * 2);
  for (;;) {
    const size = src.length + code.length + cap,
      p = engine.blood_alloc(size, 16);
    if (!p) throw Error("Worksheet too large");
    try {
      const m = new Uint8Array(engine.memory.buffer);
      m.set(src, p);
      m.set(code, p + src.length);
      const out = p + src.length + code.length,
        n = engine.recalculate(
          p,
          src.length,
          p + src.length,
          code.length,
          out,
          cap,
        );
      if (n > cap) {
        cap = n;
        continue;
      }
      const result = new TextDecoder().decode(
        new Uint8Array(engine.memory.buffer, out, n),
      );
      if (result.startsWith("\x01")) throw Error(result.slice(1));
      return result;
    } finally {
      engine.blood_free(p, size);
    }
  }
}
const view = $("viewport"),
  grid = $("grid"),
  bar = $("formula"),
  edit = $("editor"),
  menu = $("menu"),
  modal = $("modal");
const seq = (n) => Array.from({ length: n }, (_, i) => i),
  col = (x) =>
    x >= 26
      ? col(Math.floor(x / 26) - 1) + col(x % 26)
      : String.fromCharCode(65 + x),
  ref = (x, y) => col(x) + (y + 1);
const parse = s=>csvRows(s,"\t");
const tsv = (rows) => rows.map((r) => r.join("\t")).join("\n") + "\n";
const sheet = (name, rows = [[""]]) => ({
  name,
  rows,
  styles: {},
  charts: false,
});
const key = "khartoum.workbook.v1"+(demoProfile?".demo":snapshotSuffix()),
  money = (n) =>
    n.toLocaleString("en-US", {
      style: "currency",
      currency: "USD",
      minimumFractionDigits: 0,
      maximumFractionDigits: 2,
    });
function demo() {
  const rows = [
    ["Category", "Jan", "Feb", "Mar", "Apr", "May", "Jun", "H1 total"],
    ["Boarding", 1800, 1800, 1800, 1950, 1950, 1950],
    ["Feed & hay", 620, 740, 680, 790, 720, 860],
    ["Veterinary", 280, 450, 220, 610, 320, 520],
    ["Farrier", 240, 240, 360, 240, 240, 360],
    ["Training", 850, 900, 750, 1000, 950, 1100],
    ["Tack & gear", 145, 320, 120, 285, 180, 315],
    ["Transport", 180, 260, 140, 390, 240, 410],
    ["Insurance", 210, 210, 210, 210, 210, 210],
  ];
  for (let i = 1; i < rows.length; i++)
    rows[i].push("=SUM(B" + (i + 1) + ":G" + (i + 1) + ")");
  rows.push([
    "Total expenses",
    ...seq(7).map((i) => "=SUM(" + col(i + 1) + "2:" + col(i + 1) + "9)"),
  ]);
  rows.push(["Budget", 4900, 5300, 5100, 5650, 5500, 6100, "=SUM(B11:G11)"]);
  rows.push([
    "Remaining",
    ...seq(7).map((i) => "=" + col(i + 1) + "11-" + col(i + 1) + "10"),
  ]);
  const s = sheet(
    "Expenses",
    rows.map((r) => r.map(String)),
  );
  s.charts = true;
  for (let y = 0; y < 12; y++)
    for (let x = 0; x < 8; x++) {
      const st = (s.styles[ref(x, y)] = {});
      if (y === 0)
        Object.assign(st, {
          bg: "#302c30",
          color: "white",
          bold: true,
          align: x ? "right" : "left",
        });
      else if (x) st.format = "currency";
      if (y === 9)
        Object.assign(st, { bg: "#4c1921", bold: true, color: "#fff3ef" });
      else if (x === 7 && y > 0)
        Object.assign(st, { bold: true, bg: "#252326", color:"#f4eae4" });
      if (y === 11) Object.assign(st, { color: "#b42235", bold: true, bg:undefined });
    }
  return {
    name: "Stable budget",
    sheets: [
      s,
      sheet("Horses", [
        ["Horse", "Age", "Discipline", "Stall"],
        ["Khartoum", "8", "Dressage", "01"],
        ["Juniper", "6", "Jumping", "02"],
        ["Atlas", "10", "Eventing", "03"],
      ]),
      sheet("Inventory", [
        ["Item", "On hand", "Unit cost", "Total"],
        ["Hay bales", "32", "14.5", "=B2*C2"],
        ["Feed bags", "18", "31", "=B3*C3"],
        ["Saddle pads", "6", "52", "=B4*C4"],
      ]),
    ],
    index: 0,
  };
}
let book = demoProfile?exampleWorkbook():demo(),
  saved = false,
  values = [],
  a = { x: innerWidth<700?1:3, y: 9 },
  b = { ...a },
  drag = false,
  filling = false,
  zoom = 100,
  undo = [],
  redo = [],
  timer,
  dirty = false,
  rows = 50,
  cols = 20;
const current = () => book.sheets[book.index],
  raw = (x, y) => current().rows[y]?.[x] ?? "",
  styleAt = (x, y) => current().styles[ref(x, y)] || EMPTY_STYLE;
const numeric = (v) => v !== undefined && v !== "" && Number.isFinite(+v);
function notice(s) {
  clearTimeout(timer);
  $("toast").textContent = s;
  $("toast").hidden = false;
  timer = setTimeout(() => ($("toast").hidden = true), 3200);
}
function compute() {
  calculateWorkbook();
}
function rect() {
  return [
    Math.min(a.x, b.x),
    Math.min(a.y, b.y),
    Math.max(a.x, b.x),
    Math.max(a.y, b.y),
  ];
}
function each(fn) {
  const [l, t, r, d] = rect();safeArea(l,t,r,d);
  for (let y = t; y <= d; y++) for (let x = l; x <= r; x++) fn(x, y);
}
function format(patch) {
  change(() =>
    visibleArea((x, y) => {
      const id = ref(x, y);
      Object.assign((current().styles[id] ??= {}), patch);
    }),true,
  );
}
function paint(td, x, y, printing=false) {
  const v=valueAt(x,y),st=placeConditional(td,x,y,styleAt(x,y)),n=numberAt(x,y,v),num=n!==null;
  td.className=num?'num':errorsByValue[v]?'err':'';
  const formulaMode=current().showFormulas&&/^[=+@]/.test(raw(x,y));
  const text=formulaMode?raw(x,y):renderedValue(v,n,st);
  if(formulaMode)td.classList.add('show-formula');
  if(/^=SPARKLINE\(/i.test(raw(x,y))&&!formulaMode)td.classList.add('spark');
  const span = document.createElement("span");
  span.textContent=st.hideValue?'':text;
  span.className=st.wrap||text.includes('\n')?'wrapped':'';
  td.replaceChildren(span);
  const note=current().notes?.[ref(x,y)];
  td.classList.toggle('noted',!!note);
  td.title=note||errorsByValue[v]||text;
  if(st.glyph){
    const glyph=element('i','glyph',st.glyph);glyph.style.color=st.glyphColor;td.prepend(glyph);
  }
  paintControl(td,span,x,y,st,v);linkInCell(td,x,y);
  const fill=num && Number.isFinite(st.above) && n > st.above ? "#ffe49e" : st.bg || "";
  const fg=num && n < 0 && ["accounting","currency"].includes(st.format) ? "#bd4b45" : st.color || "";
  Object.assign(td.style, {
    background:fill,
    color:printing&&!fill?fg:displayColor(fg,fill),
    fontWeight: st.bold ? "650" : "",
    fontStyle: st.italic ? "italic" : "",
    textDecoration: [st.underline?"underline":"",st.strike?"line-through":""].join(" ").trim(),
    alignItems:({top:"flex-start",bottom:"flex-end"})[st.vertical]||"",
    textAlign: st.align || "",
    fontSize: st.size ? st.size + "px" : "",
    fontFamily: st.font || "",
    boxShadow:edgeShadow(st),...(st.bar?{backgroundImage:st.bar}:{}),
  });
}
function render() {
  const s = current();
  $("title").textContent = book.name;
  document.title = book.name + " · Khartoum";
  if(window.khartoumUI)window.khartoumUI.tabs($("tabs"),{
    sheets:book.sheets,index:book.index,icon,bindTab,
    choose:(i,btn)=>attempt(()=>i===book.index?tabMenu(btn,i):switchTo(i))
  });
  else $("tabs").replaceChildren(
    ...book.sheets.flatMap((s,i)=>s.hidden?[]:[tabButton(s,i)]),
  );
  renderDataLink();updateUndo();layout();highlight();
}
function highlight() {
  highlightCharts();
  paintSelection();
  const [l,t,r,d]=rect();
  $("address").value = ref(l, t) + (r === l && t === d ? "" : ":" + ref(r, d));
  $("address").style.width=Math.min(210,Math.max(87,$("address").value.length*8+26))+"px";
  bar.value = raw(a.x, a.y);
  dirty = false;
  $("stats").textContent=selectionStats();
  const st = styleAt(a.x, a.y);
  for (const prop of ["bold", "italic", "underline", "border","strike","wrap"])
    $(prop).classList.toggle("on", !!st[prop]);
  for (const f of ["currency", "percent"])
    $(f).classList.toggle("on", st.format === f);
  $("merge").classList.toggle("on",!!mergeAt(a.x,a.y));
  $("formatSelect").firstChild.textContent=formatLabels[st.format]||(st.numFmt?"Custom":"General");
  $("size").value = st.size || 13;
  const font=$("font");
  if(st.font&&!Array.from(font.options).some(o=>o.value===st.font))font.add(new Option(st.font,st.font));
  font.value=st.font||(document.documentElement.dataset.face==="sans"?"Arial":"OpenMono");
  $("quickfilter").classList.toggle("on",activeFilters().length>0);
  $("chartsBtn").classList.toggle("on", !!(current().charts||current().plots?.length));
}
function select(x, y, extend = false, reveal = true) {
  x = Math.max(0, Math.min(maxCols-1, x));
  y = Math.max(0, Math.min(maxRows-1, y));
  const merge=mergeAt(x,y);if(merge&&!extend)[x,y]=merge;
  b = {x,y};
  if(!extend)a={...b};
  if(reveal)revealCell(x,y);
  highlight();
}
function drawBudget(charts){
  const available=gridState.w-gridState.left-16;
  const single=view.clientWidth<640||available<555;
  const width=single?2*Math.max(246,available)+12:
    Math.min(available,Math.max(900,gridState.x.start(8)-gridState.left-16));
  charts.classList.toggle("compact-pair",!single&&width<870);
  Object.assign(charts.style, {
    width: width + "px",
    height: "var(--chart-height,226px)",
  });
  const actual = seq(6).map((i) => numberAt(i+1,9) || 0),
    budget = seq(6).map((i) => numberAt(i+1,10) || 0);
  const peak = Math.max(1, ...actual, ...budget),
    unit = 10 ** Math.floor(Math.log10(peak / 4)),
    step = Math.ceil(peak / 4 / unit) * unit,
    top = step * 4;
  const frame = document.createElement("div");
  frame.className = "chart";
  frame.innerHTML =
    '<div class="row"><b>Monthly expenses</b><div class="grow"></div><small><i style="--dot:var(--chart-a)"></i>Actual</small><small><i style="--dot:var(--chart-b)"></i>Budget</small></div>';
  const ring = document.createElement("div");
  ring.className = "chart";
  charts.append(frame, ring);
  const w = frame.clientWidth - parseFloat(getComputedStyle(frame).paddingInlineStart)*2,
    dx = (w - 58) / 6,
    bw = Math.min(26, dx * 0.32);
  let plot =
    '<svg class="plot" viewBox="0 0 ' +
    w +
    ' 180" font-family="Arial" font-size="11" fill="#65736f">';
  for (let i = 0; i <= 4; i++) {
    const y = 154 - 34 * i;
    plot +=
      '<text x="0" y="' +
      (y + 4) +
      '">' +
      money(step * i) +
      '</text><path stroke="#e2e9e6" stroke-dasharray="3 3" d="M49 ' +
      y +
      "H" +
      w +
      '"/>';
  }
  for (let i = 0; i < 6; i++) {
    const x = 50 + dx * (i + 0.5);
    plot +=
      '<text text-anchor="middle" x="' + x + '" y="174" class="month"></text>';
    [actual[i], budget[i]].forEach((v, j) => {
      const h = Math.max(0, (v / top) * 136);
      plot +=
        '<rect x="' +
        (x + (j ? 1.5 : -bw - 1.5)) +
        '" y="' +
        (154 - h) +
        '" width="' +
        bw +
        '" height="' +
        h +
        '" rx="1" fill="' +
        (j ? "var(--chart-b)" : "var(--chart-a)") +
        '"><title>' +
        money(v) +
        "</title></rect>";
    });
  }
  frame.insertAdjacentHTML("beforeend", plot + "</svg>");
  frame
    .querySelectorAll(".month")
    .forEach(
      (node, i) => (node.textContent = (valueAt(i+1,0) || "").slice(0, 9)),
    );
  const cats = seq(8)
    .map((i) => ({
      label: valueAt(0,i+1) || "Other",
      n: Math.max(0, numberAt(7,i+1) || 0),
    }))
    .sort((l, r) => r.n - l.n);
  const total = cats.reduce((s, c) => s + c.n, 0),
    groups = [
      ...cats.slice(0, 4),
      { label: "Other", n: cats.slice(4).reduce((s, c) => s + c.n, 0) },
    ];
  const colors = ["var(--chart-a)","var(--chart-ink)","var(--chart-d)","var(--chart-c)","var(--chart-e)"];
  ring.innerHTML =
    '<div class="row"><b>Expense breakdown</b></div><div class="ring"><svg viewBox="0 0 170 170"></svg><div class="keys"></div></div>';
  const svg = ring.querySelector("svg");
  let start = 0;
  groups.forEach(({ label, n }, i) => {
    const percent = total ? (n / total) * 100 : 0;
    svg.insertAdjacentHTML(
      "beforeend",
      '<circle cx="85" cy="85" r="69" stroke="' +
        colors[i] +
        '" stroke-width="23" fill="none" pathLength="100" stroke-dasharray="' +
        Math.max(0, percent - 0.45) +
        ' 100" stroke-dashoffset="' +
        -start +
        '" transform="rotate(-90 85 85)"/>',
    );
    start += percent;
    const item = document.createElement("div");
    item.className = "legend";
    item.innerHTML =
      '<i style="--dot:' +
      colors[i] +
      '"></i><span>' +
      Math.round(percent) +
      "%</span>";
    item.lastChild.before(label.slice(0, 13));
    ring.querySelector(".keys").append(item);
  });
  svg.insertAdjacentHTML(
    "beforeend",
    '<g text-anchor="middle" fill="var(--strong)"><text x="85" y="84" font-size="18" font-weight="bold">' +
      money(total) +
      '</text><text x="85" y="102" font-size="11" fill="var(--muted)">Total</text></g>',
  );
}
function button(title, image, fn, id) {
  const btn = document.createElement("button");
  btn.title = title;
  btn.setAttribute("aria-label", title);
  if (id) btn.id = id;
  if (image) btn.innerHTML = icon(image);
  btn.onclick = () => {
    try {
      fn(btn);
    } catch (e) {
      notice(e.message || String(e));
    }
  };
  return btn;
}
function popup(el, options, colors = false) {
  menu.replaceChildren();
  menu.className = colors ? "colors" : "";
  for (const [name, fn, img] of options) {
    const btn = button(name, img, () => {
      menu.hidden = true;
      focusGrid();fn();
    });
    if (colors) btn.style.background = name;
    else btn.append(name);
    menu.append(btn);
  }
  menu.hidden = false;
  const r = el.getBoundingClientRect();
  menu.style.left =
    Math.max(4, Math.min(innerWidth - menu.offsetWidth - 6, r.left)) + "px";
  menu.style.top =
    (r.bottom + menu.offsetHeight + 6 < innerHeight
      ? r.bottom + 4
      : Math.max(0, r.top - menu.offsetHeight - 4)) + "px";
}
document.addEventListener("pointerdown", (e) => {
  if (!menu.contains(e.target)) menu.hidden = true;
});
function ask(title, initial, fn, hint = "", action = "Save", macro = false) {
  const input = macro ? $("code") : $("entry");
  $("heading").textContent = title;
  $("hint").textContent = hint;
  $("confirm").textContent = action;
  modal.classList.toggle('macro-dialog',macro);
  $('macroControls').hidden=$('macroActions').hidden=$('macroGuide').hidden=$('previewMacro').hidden=!macro;
  $('macroPreview').hidden=true;
  $("code").hidden = $("load").hidden = !macro;
  $("entry").hidden = macro;
  $("problem").textContent = "";
  input.value = initial;
  modal.showModal();
  input.select();
  $("dialogForm").onsubmit = (e) => {
    e.preventDefault();
    try {
      const v=macro?input.value:input.value.trim();
      if (!v) throw Error("Enter a value");
      fn(v);
      modal.close();
      focusGrid();
    } catch (e) {
      $("problem").textContent = e.message;if(macro)focusError(input);
    }
  };
}
$("cancel").onclick = $("close").onclick = () => modal.close();
function nameCheck(s, idx = -1) {
  validateName(s);
  if (
    book.sheets.some(
      (v, i) => i !== idx && v.name.toLowerCase() === s.toLowerCase(),
    )
  )
    throw Error("A sheet with this name already exists");
}
function add(s) {
  if (book.sheets.length >= 128)
    throw Error("This workbook already has 128 sheets.");
  rememberTab();
  change(() => {
    book.sheets.push(s);
    book.index = book.sheets.length - 1;
  });
  switchTo(book.index);
}
$("add").onclick = () =>
  ask(
    "New sheet",
    uniqueName("Sheet " + (book.sheets.length + 1)),
    (v) => {
      nameCheck(v);
      add(sheet(v));
    },
    "",
    "Create",
  );
$("list").onclick=()=>showAllSheets($("list"));
function tabMenu(el, i) {
  const opts = [
    [
      "Rename",
      () =>
        ask("Rename sheet", current().name, (v) => {
          nameCheck(v, i);
          change(() => {
            for(const tab of book.sheets){
              if(tab.pivot?.sheet===current().name)tab.pivot.sheet=v;
              for(const rule of tab.validations||[]){
                if(rule.kind!=='range'||!rule.source.includes('!'))continue;
                if(sourceArea(rule.source).i===i)rule.source=sheetPrefix(v)+rule.source.slice(rule.source.lastIndexOf('!')+1);
              }
            }
            adjustQueryParams(i,v);
            model.renameSheet(i, v);
            current().name = v;
            refreshFormulas();
          });
        }),
      "Pencil",
    ],
    [
      "Duplicate",
      () =>
        ask("Duplicate sheet", current().name + " copy", (v) => {
          nameCheck(v);
          add({ ...structuredClone(current()), name: v });
        }),
      "Copy",
    ],
  ];
  opts.push(...tabOptions(el,i));
  if (book.sheets.some((s,k)=>k!==i&&!s.hidden))
    opts.push([
      "Delete sheet",
      () => {
        change(() => {
          adjustQueryParams(i,null);
          model.deleteSheet(i);
          book.sheets.splice(i, 1);
          refreshFormulas();
          book.index = book.sheets.findIndex(tab=>!tab.hidden);
        });
        switchTo(book.index);
        notice("Sheet removed. Undo to restore.");
      },
      "Trash2",
    ]);
  popup(el, opts);
}
function choose(ext, fn) {
  const input = $("upload");
  input.accept = ext;
  input.value = "";
  input.onchange = async () => {
    try {
      const file = input.files[0];
      if (file) fn(await file.text(), file.name);
    } catch (e) {
      notice(e.message);
    }
  };
  input.click();
}
function download(filename, content, type = "text/tab-separated-values") {
  const link = document.createElement("a");
  link.href = URL.createObjectURL(new Blob([content], { type }));
  link.download = filename;
  link.click();
  setTimeout(() => URL.revokeObjectURL(link.href), 1500);
}
$("file").onclick = () =>
  popup($("file"), [
    ["Open workbook…", openBook, "FolderOpen"],
    ...(originalSnapshot?[["Open original snapshot…",openOriginal,"RotateCcw"]]:[]),
    ["Local workbooks…",()=>localLibrary(false),"FolderOpen"],
    ["Save a version…",versionPrompt,"FileClock"],
    ["Version history…",()=>localLibrary(true),"History"],
    ["Compare with file…",chooseComparison,"ArrowLeftRight"],
    ["Make a copy…",duplicateWorkbook,"Copy"],
    ["Print / PDF…",printDialog,"Printer"],
    [
      "New workbook",
      () =>
        ask(
          "New workbook",
          "Untitled",
          (name) => loadBook({ name, index: 0, sheets: [sheet("Sheet1")] }),
          "Open other workbooks from Local workbooks.",
          "Create",
        ),
      "FilePlus2",
    ],
    [
      "Import CSV",
      () =>
        choose(".csv", (txt, name) => {
          const title = uniqueName(name.slice(0, -4));
          add(sheet(title, csvRows(txt)));
        }),
      "FileUp",
    ],
    [
      "Rename workbook",
      () =>
        ask("Workbook name", book.name, (v) => change(() => (book.name = v))),
      "Pencil",
    ],
    ["New worksheet", () => $("add").click(), "FilePlus2"],
    [
      "Import TSV",
      () =>
        choose(".tsv,.txt", (txt, name) => {
          const s = uniqueName(name.replace(/\.[^.]+$/, ""));
          add(sheet(s, parse(txt)));
        }),
      "FileUp",
    ],
  ]);
$("export").onclick = () =>
  popup($("export"), [
    ["Excel workbook (.xlsx)", () => excelDownload(), "FileSpreadsheet"],
    ["Excel values only (.xlsx)", () => excelDownload(true), "FileSpreadsheet"],
    ["Portable workbook (.html)…",portableDialog,"PackageOpen"],
    ["Print / PDF…",printDialog,"Printer"],
    [
      "Khartoum workbook",
      () =>
        download(
          book.name + ".khartoum",
          serializeBook(),
          "application/json",
        ),
      "Download",
    ],
    ["Save to bucket…",()=>dataStudio("objects",{save:"khartoum"}),"CloudUpload"],
    ["CSV values", csvDownload, "Table2"],
    [
      "TSV with formulas",
      () => download(current().name + ".tsv", delimited("\t",true)),
      "Sheet",
    ],
    [
      "TSV values only",
      () => download(current().name + " values.tsv", delimited("\t",false)),
      "Table2",
    ],
  ]);
$("macro").onclick=()=>recording?setRecording(false):showMacroEditor();
const tools = $("tools");
function tool(id, label, img, fn) {
  const btn = button(label, img, fn, id);
  tools.append(btn);
  return btn;
}
function divider() {
  tools.insertAdjacentHTML("beforeend", '<span class="rule"></span>');
}
function dropdown(id, label, opts) {
  const s = document.createElement("select");
  s.id = id;
  s.title = label;
  s.setAttribute("aria-label", label);
  for (const o of opts) s.add(new Option(o, o));
  s.onchange = () => {attempt(()=>format({ [id]: s.value }));focusGrid()};
  tools.append(s);
}
tool("undo", "Undo", "Undo2", () => historyStep(undo, redo));
tool("redo", "Redo", "Redo2", () => historyStep(redo, undo));
divider();
dropdown("font", "Font", ["OpenMono","Arial","Georgia","Verdana","Monospace"]);
dropdown("size", "Font size", [10, 11, 12, 13, 14, 16, 18, 20, 24]);
divider();
function toggle(prop) {
  return () => format({ [prop]: !styleAt(a.x, a.y)[prop] });
}
for (const p of ["Bold", "Italic", "Underline"])
  tool(p.toLowerCase(), p, p, toggle(p.toLowerCase()));
for (const [p, img, label, color] of [
  ["color", "Baseline", "Text color", "#ff5067"],
  ["bg", "PaintBucket", "Fill color", "#ffcc83"],
]) {
  const btn = tool(p, label, img, (el) =>
    popup(
      el,
      [
        "#ff5067",
        "#e4193a",
        "#4c1921",
        "#ffcc83",
        "#f5f2eb",
        "#ffffff",
        "#dce4e2",
        "#84948e",
        "#44564e",
        "#15251e",
        "#e0f5eb",
        "#85d9b9",
        "#2ab488",
        "#302c30",
        "#084132",
        "#dce9fe",
        "#9ebceb",
        "#688bd6",
        "#4664ab",
        "#19325c",
        "#fff0c5",
        "#efb35e",
        "#ef855f",
        "#cc4949",
        "#8e283d",
      ].map((c) => [
        c,
        () => {
          format({ [p]: c });
          btn.style.setProperty("--tint", c);
        },
      ]),
      true,
    ),
  );
  btn.className = "tint";
  btn.style.setProperty("--tint", color);
}
divider();
for (const pos of ["Left", "Center", "Right"])
  tool("align" + pos, "Align " + pos, "Align" + pos, () =>
    format({ align: pos.toLowerCase() }),
  );
tool("border", "Cell borders", "Grid2X2", toggle("border"));
divider();
for (const [p, img] of [
  ["currency", "DollarSign"],
  ["percent", "Percent"],
])
  tool(p, p === "currency" ? "Currency" : "Percentage", img, () =>
    applyNumberFormat(styleAt(a.x, a.y).format === p ? "general" : p),
  );
divider();
tool("sum", "Insert function", "Sigma", (el) =>
  popup(
    el,
    ["SUM", "AVERAGE", "COUNT", "MIN", "MAX"].map((op) => [
      op,
      () => {
        const [l, t, r, d] = rect();
        const range = l !== r || t !== d;
        if (!range && !t) {
          startEdit("=" + op + "(");
          return;
        }
        const target = range ? d + 1 : t;
        if (target >= maxRows || raw(l, target)) {
          notice("Choose a range with a blank cell below it.");
          return;
        }
        const formula =
          "=" +
          op +
          "(" +
          ref(l, range ? t : 0) +
          ":" +
          ref(r, range ? d : t - 1) +
          ")";
        writeCells(() => set(l, target, formula));
        select(l, target);
        focusGrid();
      },
    ]),
  ),
);
tool(
  "chartsBtn",
  "Insert a chart",
  "ChartColumnIncreasing",
  () => chartDialog(),
);
function scale(n) {
  zoom = Math.min(150, Math.max(60, n));
  layout();
}
$("minus").onclick = () => scale(zoom - 10);
$("plus").onclick = () => scale(zoom + 10);
$("scale").onclick = () => scale(100);
function startEdit(initial = raw(a.x, a.y)) {
  revealCell(a.x,a.y);
  const c=cellBox(a.x,a.y);
  edit.hidden = false;
  Object.assign(edit.style, {
    left: c.offsetLeft + "px",
    top: c.offsetTop + "px",
    width: Math.max(c.offsetWidth, initial.length * 8 + 32) + "px",
    height: c.offsetHeight + "px",
  });
  edit.value = bar.value = initial;
  dirty = initial !== raw(a.x, a.y);
  edit.focus();
  edit.setSelectionRange(initial.length, initial.length);updateEditor(edit);
}
$("address").onkeydown = (e) => {
  if (e.key === "Escape") {
    highlight();
    focusGrid();
    return;
  }
  if (e.key !== "Enter") return;
  try{goTo(e.target.value);focusGrid()}catch(err){notice(err.message);highlight()}
};
window.addEventListener("resize", layout);
window.addEventListener("keydown", (e) => {
  if (e.key === "Escape") menu.hidden = true;
});
function startKhartoum(){
  installWorkspace();
  watchViewport();
  installFeatures();
  installEditing();
  installFormatting();
  installInputs();
  startWorkbook();
}
// Vite's module installs the React view adapters before DOMContentLoaded.
// Standalone HTML and portable exports keep their synchronous startup.
if(document.currentScript.hasAttribute("data-vite"))window.addEventListener("DOMContentLoaded",startKhartoum,{once:true});
else startKhartoum();
