// Lightweight Playwright smoke test for CI: verifies mock Outlook and extension HTML pages
// render without uncaught page errors in standard headless Chromium (no MV3 serviceworker needed).
"use strict";
const path = require("path");
const fs = require("fs");
const assert = require("assert");
const { chromium } = require("playwright");

let passed = 0, failed = 0;
async function test(name, fn) {
  try { await fn(); passed++; console.log("  ok   " + name); }
  catch (e) { failed++; console.log("  FAIL " + name + "\n       " + (e && e.message)); }
}

(async () => {
  const browser = await chromium.launch({
    executablePath: process.env.CHROME_BIN || undefined, // a system Chromium, as in e2e and dock tests
    headless: true,
    args: process.env.CI ? ["--no-sandbox", "--disable-dev-shm-usage"] : []
  });
  const ctx = await browser.newContext({ viewport: { width: 1280, height: 800 } });
  const extDir = path.resolve(__dirname, "..", "extension");
  const mockHtml = fs.readFileSync(path.join(__dirname, "mock-outlook.html"), "utf8");

  await test("mock-outlook.html loads and renders search box without page errors", async () => {
    const p = await ctx.newPage();
    const errs = [];
    p.on("pageerror", (e) => errs.push(e.message));
    await p.setContent(mockHtml);
    await p.waitForSelector("#topSearchInput", { timeout: 5000 });
    await p.fill("#topSearchInput", "budget");
    await p.keyboard.press("Enter");
    await p.waitForSelector('#lb [role="option"]', { timeout: 5000 });
    const rows = await p.locator('#lb [role="option"]').count();
    assert.ok(rows > 0, "expected mock email rows, got " + rows);
    assert.strictEqual(errs.length, 0, errs.join("; "));
    await p.close();
  });

  // Minimal chrome.* stub so popup.html / options.html / report.html initialize cleanly over file://.
  const manifestVersion = JSON.parse(fs.readFileSync(path.join(extDir, "manifest.json"), "utf8")).version;
  const chromeStub = (ver) => {
    const noop = () => {};
    const asyncEmpty = () => Promise.resolve({});
    window.chrome = {
      runtime: { id: "smoke-test", getManifest: () => ({ version: ver }), sendMessage: () => Promise.resolve({}), onMessage: { addListener: noop } },
      storage: {
        sync: { get: (_k, cb) => { if (cb) cb({}); return asyncEmpty(); }, set: (_v, cb) => { if (cb) cb(); return Promise.resolve(); } },
        local: { get: (_k, cb) => { if (cb) cb({}); return asyncEmpty(); }, set: (_v, cb) => { if (cb) cb(); return Promise.resolve(); } },
        session: { get: (_k, cb) => { if (cb) cb({}); return asyncEmpty(); }, onChanged: { addListener: noop } },
        onChanged: { addListener: noop }
      },
      tabs: { query: () => Promise.resolve([]), onUpdated: { addListener: noop } }
    };
  };

  for (const [file, selectors] of [
    ["popup.html", ["#qHistory"]],
    ["options.html", ["#sliceBy"]],
    ["report.html", ["#cardsView", "#flag_important"]]
  ]) {
    await test(`extension/${file} loads and renders ${selectors.join(", ")} without page errors`, async () => {
      const p = await ctx.newPage();
      const errs = [];
      p.on("pageerror", (e) => errs.push(e.message));
      await p.addInitScript(chromeStub, manifestVersion);
      await p.goto("file://" + path.join(extDir, file));
      for (const selector of selectors) await p.waitForSelector(selector, { state: "attached", timeout: 5000 });
      if (file === "popup.html") {
        await p.click('#adv button[type="submit"]');
        await p.waitForSelector(".dsf-warn:not([hidden])", { timeout: 2000 });
      }
      assert.strictEqual(errs.length, 0, errs.join("; "));
      await p.close();
    });
  }

  await browser.close();
  console.log(`\n${passed} passed, ${failed} failed`);
  process.exit(failed ? 1 : 0);
})();
