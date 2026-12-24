// Run with playwright-core installed. Set CHROME to use a local Chromium binary.
const { chromium } = require("playwright-core"),
  assert = require("node:assert/strict");
const { pathToFileURL } = require("node:url"),
  path = require("node:path");
(async () => {
  const browser = await chromium.launch({ executablePath: process.env.CHROME });
  try {
    const p = await browser.newPage({ viewport: { width: 1280, height: 860 } });
    const errors = [];
    p.on("pageerror", (e) => errors.push(e.message));
    p.setDefaultTimeout(15000);
    await p.goto(pathToFileURL(path.join(__dirname, "../Khartoum.html")).href);
    const value = (id) =>
      p.evaluate((id) => document.getElementById(id).value, id);
    const get = (x, y) =>
      p.evaluate(([x, y]) => cell(x, y).textContent, [x, y]);
    assert.equal(await value("formula"), "=SUM(D2:D9)");
    const point = (x, y) =>
      p.locator("tbody tr:nth-child(" + y + ") td:nth-child(" + (x + 1) + ")");
    await point(2, 2).dblclick();
    await p.fill("#editor", "2000");
    await p.keyboard.press("Enter");
    assert.equal(await get(1, 9), "$4,525");
    assert.equal(await get(7, 9), "$29,735");
    await p.click("#undo");
    assert.equal(await get(1, 9), "$4,325");
    await p.click("#redo");
    assert.equal(await get(1, 9), "$4,525");
    await point(2, 2).click();
    await p.fill("#formula", "=1000+800");
    await p.keyboard.press("Enter");
    assert.equal(await get(1, 9), "$4,325");
    await p.click("#macro");
    await p.fill("#code", "SET B2 1900\nASSERT B10 4425");
    await p.click("#confirm");
    assert.equal(await get(1, 9), "$4,425");
    await p.click("#macro");
    await p.fill("#code", "SET B2 50\nASSERT B10 0");
    await p.click("#confirm");
    assert.match(await p.textContent("#problem"), /Macro line 2/);
    await p.click("#cancel");
    assert.equal(await get(1, 9), "$4,425");
    await p.reload();
    assert.equal(await get(1, 9), "$4,425");
    await p.click("#add");
    await p.fill("#entry", "Trial");
    await p.click("#confirm");
    await p.keyboard.type("=9*7");
    await p.keyboard.press("Enter");
    assert.equal(await get(0, 0), "63");
    await point(2, 1).click();
    await p.keyboard.type("=A1+1");
    await p.keyboard.press("Enter");
    await point(2, 1).click();
    const box = await point(2, 1).boundingBox();
    await p.mouse.move(box.x + box.width - 2, box.y + box.height - 2);
    await p.mouse.down();
    await p.mouse.move(box.x + box.width - 10, box.y + box.height * 2.5, {
      steps: 5,
    });
    await p.mouse.up();
    assert.equal(await p.evaluate(() => raw(1, 2)), "=A3+1");
    await p.click("#tabs button:first-child");
    assert.equal(await get(1, 9), "$4,425");
    await p.click("#export");
    const dl = p.waitForEvent("download");
    await p.getByText("TSV with formulas").click();
    const saved = await dl;
    assert.match(
      require("node:fs").readFileSync(await saved.path(), "utf8"),
      /=SUM\(B2:B9\)/,
    );
    await p.setViewportSize({ width: 390, height: 765 });
    await p.click("#file");
    await p.getByText("Import TSV").click();
    await p.setInputFiles("#upload", path.join(__dirname, "../stable.tsv"));
    await p.waitForFunction(() => current().name === "stable");
    assert.equal(await get(3, 5), "15060");
    assert.deepEqual(errors, []);
    console.log("Worksheet tests passed");
  } finally {
    await browser.close();
  }
})();
