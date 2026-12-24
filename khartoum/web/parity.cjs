const { chromium } = require("playwright-core"),
  assert = require("node:assert/strict"),
  path = require("node:path"),
  fs = require("node:fs"),
  { pathToFileURL } = require("node:url");
(async () => {
  const browser = await chromium.launch({ executablePath: process.env.CHROME });
  try {
    const p = await browser.newPage({ viewport: { width: 1330, height: 900 } });
    p.setDefaultTimeout(15000);
    const errors = [];
    p.on("pageerror", (e) => {
      errors.push(e.message);
      console.log(e.message);
    });
    await p.goto(
      pathToFileURL(path.resolve(__dirname, "../Khartoum.html")).href,
    );
    const run = (fn) => p.evaluate(fn);
    await p.getByRole("button", { name: "Formulas", exact: true }).click();
    await p.click("#examples");
    const results = await run(() => values.slice(1).map((r) => r[5]));
    console.log("Formula lab:", results);
    assert.deepEqual(results, [
      "110",
      "30",
      "30",
      "2",
      "15",
      "240",
      "Order",
      "No price",
      "50",
      "50",
      "1",
      "16.67",
      "Feed, Vet",
      "2026-02-01",
      "20",
      "100",
      "-$100.00",
      "10",
      "20",
      "Feed",
      "Vet",
      "Tack",
      "1",
      "4",
    ]);
    assert.equal(await run(() => values[24][7]), "6");
    await run(() =>
      change(() => set(7, 1, "=Expenses!$B$2+SUM(Inventory!B2:B4)")),
    );
    assert.equal(await run(() => values[1][7]), "1856");
    await run(() => {
      switchTo(0);
      change(() => set(1, 1, "1999"));
      switchTo(3);
    });
    assert.equal(await run(() => values[1][7]), "2055");
    await run(() => {
      switchTo(0);
      change(() => {
        model.renameSheet(0, "My costs");
        current().name = "My costs";
        refreshFormulas();
      });
      switchTo(3);
    });
    assert.equal(
      await run(() => raw(7, 1)),
      "='My costs'!$B$2+SUM(Inventory!B2:B4)",
    );
    await run(() => {
      select(8, 0);
      view.focus();
    });
    await p.keyboard.type("=xlo");
    await p.keyboard.press("Tab");
    assert.equal(await p.inputValue("#editor"), "=XLOOKUP(");
    await p.keyboard.press("Escape");
    await p.fill("#formula", "=SUM(");
    await p.locator("tbody tr:nth-child(2) td:nth-child(3)").click();
    assert.equal(await p.inputValue("#formula"), "=SUM(B2");
    await p.keyboard.press("F4");
    assert.equal(await p.inputValue("#formula"), "=SUM($B$2");
    await p.keyboard.type(")");
    await p.keyboard.press("Enter");
    assert.equal(await run(() => values[0][8]), "10");
    await run(() => {
      select(9, 0);
      change(() => set(9, 0, "=$B2+C$2+$B$2"));
      select(10, 1, true);
      change(() => autoFill());
    });
    assert.equal(await run(() => raw(10, 1)), "=$B3+D$2+$B$2");
    await run(() => {
      switchTo(2);
      select(0, 1);
      shiftGrid("row", false);
    });
    assert.equal(await run(() => raw(3, 2)), "=B3*C3");
    await run(() => {
      select(0, 1);
      shiftGrid("row", true);
      select(0, 1);
      select(3, 3, true);
      sortRange(1);
    });
    assert.equal(await run(() => raw(0, 1)), "Feed bags");
    assert.equal(await run(() => raw(3, 1)), "=B2*C2");
    assert.equal(await run(() => values[1][3]), "558");
    await run(() => {
      switchTo(3);
    });
    const exportFile = async (label) => {
      const dl = p.waitForEvent("download");
      await p.click("#export");
      await p.getByText(label, { exact: true }).click();
      return fs.readFileSync(await (await dl).path());
    };
    const native = await exportFile("Khartoum workbook"),
      excel = await exportFile("Excel workbook (.xlsx)");
    assert.equal(excel.slice(0, 2).toString(), "PK");
    if (process.env.SAMPLE) fs.writeFileSync(process.env.SAMPLE, excel);
    async function open(name, buffer) {
      await p.click("#file");
      await p.getByText("Open workbook…").click();
      await p.setInputFiles("#upload", {
        name,
        mimeType: "application/octet-stream",
        buffer,
      });
    }
    await run(() =>
      loadBook({ name: "Fresh", index: 0, sheets: [sheet("Blank")] }),
    );
    await open("Budget.xlsx", excel);
    await p.waitForFunction(()=>book.name==="Budget");
    console.log("Import:", await p.textContent("#toast"));
    assert.equal(await run(() => book.sheets.length), 4);
    assert.equal(await run(() => book.sheets[0].name), "My costs");
    await run(() => switchTo(3));
    assert.equal(await run(() => values[1][7]), "2055");
    await open("test.khartoum", native);
    await p.waitForFunction(() => book.name === "Stable budget");
    assert.equal(await run(() => book.sheets[0].charts), true);
    assert.deepEqual(
      await run(() => csvRows('Name,Price\r\n"Hay, large","two ""bales"""')),
      [
        ["Name", "Price"],
        ["Hay, large", 'two "bales"'],
      ],
    );
    await run(() => {
      switchTo(3);
      select(1, 1);
      select(1, 4, true);
      defineName();
    });
    await p.fill("#entry", "Costs");
    await p.click("#confirm");
    assert.equal(await p.textContent("#problem"), "");
    await run(() => change(() => set(10, 5, "=SUM(Costs)")));
    assert.equal(await run(() => values[5][10]), "110");
    await run(() => {
      select(0, 0);
      select(2, 4, true);
      pivot();
    });
    assert.deepEqual(await run(() => values[1]), ["Feed", "2", "6", "3"]);
    await run(() => {
      select(0, 0);
      select(2, 3, true);
      addChart("line");
    });
    assert.equal(await p.locator("#charts polyline").count(), 2);
    await run(() => {
      select(4, 1);
      format({ choices: ["Open", "Closed"] });
    });
    await p.click(".dropdown");
    await p.getByText("Closed", { exact: true }).click();
    assert.equal(await run(() => raw(4, 1)), "Closed");
    await run(() => {
      select(2, 1);
      format({ above: 5 });
    });
    assert.equal(
      await run(() => cell(2, 1).style.background),
      "rgb(255, 228, 158)",
    );
    await run(() => {
      select(0, 0);
      change(() => (current().filter = { x: 0, text: "Feed" }));
    });
    assert.equal(await run(() => grid.rows[3].hidden), true);
    const newExcel = await exportFile("Excel workbook (.xlsx)");
    await open("Named.xlsx", newExcel);
    await p.waitForFunction(() => book.name === "Named");
    await run(() => switchTo(3));
    assert.equal(await run(() => values[5][10]), "110");
    await open("bad.xlsx", Buffer.from("not a workbook"));
    await p.waitForFunction(()=>!$("toast").hidden&&!$("toast").textContent.startsWith("Opened"));
    assert.equal(await run(() => book.name), "Named");
    await run(() => {
      select(11, 1);
      change(() => set(11, 1, "=MADEUP(1)"));
    });
    assert.equal(await run(() => values[1][11]), "#NAME?");
    await run(() => change(() => set(11, 1, "=1/0")));
    assert.equal(await run(() => values[1][11]), "#DIV/0!");
    assert.deepEqual(errors, []);
    console.log("Workbook tests passed");
  } finally {
    await browser.close();
  }
})();
