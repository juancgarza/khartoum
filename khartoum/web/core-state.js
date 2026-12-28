"use strict";
// Shared by the worksheet and the command-line workbook reader.
const seq = (n) => Array.from({ length: n }, (_, i) => i),
  ref = (x, y) => col(x) + (y + 1);
const parse = s=>csvRows(s,"\t");
const tsv = (rows) => rows.map((r) => r.join("\t")).join("\n") + "\n";
const sheet = (name, rows = [[""]]) => ({
  name,
  rows,
  styles: {},
  charts: false,
});
const current = () => book.sheets[book.index],
  raw = (x, y) => current().rows[y]?.[x] ?? "",
  styleAt = (x, y) => sheetCellStyle(current(),x,y);
const numeric = (v) => v !== undefined && v !== "" && Number.isFinite(+v);
const money = (n) =>
    n.toLocaleString("en-US", {
      style: "currency",
      currency: "USD",
      minimumFractionDigits: 0,
      maximumFractionDigits: 2,
    });
function rect() {
  const held=activeBlock();
  if(held)return held.work.slice();
  return [
    Math.min(a.x, b.x),
    Math.min(a.y, b.y),
    Math.max(a.x, b.x),
    Math.max(a.y, b.y),
  ];
}
