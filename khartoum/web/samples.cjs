// Rebuild the portable examples from the app in a fresh browser profile.
// No external store, browser cookies or startup files participate.
const fs=require("node:fs"),path=require("node:path"),zlib=require("node:zlib");
const ExcelJS=require("exceljs"),test=require("./harness.cjs");
test("Demo data and sample documents",async({p,run,assert,exportFile})=>{
  const out=path.resolve(__dirname,"../examples");
  fs.mkdirSync(out,{recursive:true});
  const write=(file,data)=>fs.writeFileSync(path.join(out,file),data);
  await p.waitForFunction(()=>window.khartoumReady);
  await run(()=>{loadBook(exampleWorkbook());select(3,9)});
  const {csv,sales,data}=await run(()=>({
    csv:book.sheets.map((s,i)=>[s.name,printContext(i,()=>delimited(",",false))]),
    sales:salesExample(),data:serializeBook()
  }));
  for(const [name,source] of csv)write(name+".csv",source);
  assert.match(csv[0][1],/Total expenses,4325,4920,4280,5475,4810,5725,29535/);
  write("stable-sales.json",JSON.stringify(sales,null,2)+"\n");
  write("Stable-budget.khartoum",data+"\n");
  const times=[
    ["Khartoum",8,62.4],["Juniper",6,65.2],["Atlas",10,71.1],
    ["Juniper",6,63.9],["Khartoum",8,61.7],["Atlas",10,67.3]
  ];
  const lines=times.map(([horse,age,seconds],i)=>JSON.stringify({heat:i<3?1:2,horse,age,seconds})).join("\n")+"\n";
  write("races.jsonl.gz",zlib.gzipSync(lines));
  await p.evaluate(()=>document.fonts.ready);
  const pdf=await p.pdf({preferCSSPageSize:true,printBackground:true});
  assert.equal(pdf.subarray(0,5).toString(),"%PDF-");
  write("Stable-budget.pdf",pdf);
  await run(()=>{
    formulaLab();change(()=>{
      set(4,26,"Cross-sheet total");set(5,26,"=SUM(Expenses!B10:G10)");
      set(4,27,"Average per horse");set(5,27,"=F27/COUNTA(Horses!A2:A4)");
      book.name="Khartoum formula lab";
      current().widths[5]=208;
      current().print={orientation:"landscape",fit:"page",grid:true};
    });
    select(5,9);
  });
  const excel=await exportFile("Excel workbook (.xlsx)");
  const workbook=new ExcelJS.Workbook();await workbook.xlsx.load(excel);
  const lab=workbook.getWorksheet("Formula lab");
  assert.equal(lab.getCell("F27").value.result,29535);
  assert.equal(lab.getCell("F28").value.result,9845);
  console.log("Formula-lab.xlsx contains "+workbook.worksheets.length+" sheets. Cross-sheet sum equals "+lab.getCell("F27").value.result);
  write("../Formula-lab.xlsx",excel);
  write("Formula-lab-values.xlsx",await exportFile("Excel values only (.xlsx)"));
  write("Formula-lab.khartoum",await run(()=>serializeBook())+"\n");
});
