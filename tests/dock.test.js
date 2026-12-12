// Bottom-dock test: the results page appears as a panel inside the (mock) Outlook tab, no extra
// tab or window opens, and the panel can be collapsed and closed. Run: npm run test:dock
"use strict";
const path = require("path");
const fs = require("fs");
const os = require("os");
const assert = require("assert");
const { chromium } = require("playwright");

const EXT = path.resolve(process.env.EXT_DIR || path.join(__dirname, "..", "extension"));
const MOCK = fs.readFileSync(path.join(__dirname, "mock-outlook.html"), "utf8");
let passed = 0, failed = 0;
async function test(name, fn) {
  try { await fn(); passed++; console.log("  ok   " + name); }
  catch (e) { failed++; console.log("  FAIL " + name + "\n       " + (e && e.message)); }
}

(async () => {
  const ctx = await chromium.launchPersistentContext(fs.mkdtempSync(path.join(os.tmpdir(), "ds-dock-")), {
    headless: false, viewport: { width: 1280, height: 800 }, executablePath: process.env.CHROME_BIN || undefined,
    args: ["--headless=new", `--disable-extensions-except=${EXT}`, `--load-extension=${EXT}`]
  });
  let csp = null; // a page rule that forbids framing anything but Outlook itself
  await ctx.route("https://outlook.office.com/**", (r) => r.fulfill({ contentType: "text/html", body: MOCK, headers: csp ? { "Content-Security-Policy": csp } : {} }));
  const sw = ctx.serviceWorkers()[0] || await ctx.waitForEvent("serviceworker");
  const errors = [];
  const ol = await ctx.newPage();
  ol.on("pageerror", (e) => errors.push("outlook: " + e.message));
  await ol.goto("https://outlook.office.com/mail/");
  await ol.waitForSelector("#m365-deep-search-btn");
  const olId = await sw.evaluate(async () => (await chrome.tabs.query({ url: "https://outlook.office.com/*" }))[0].id);
  const pagesBefore = ctx.pages().length;

  console.log("bottom dock");
  await sw.evaluate((x) => startJob({ raw: "budget", sourceTabId: x, history: false }), olId);
  await ol.waitForFunction(() => !!document.getElementById("m365-deep-search-dock"), null, { timeout: 15000 });
  await test("the dock appears inside the Outlook tab", async () => {
    assert.ok(await ol.evaluate(() => !!document.getElementById("m365-deep-search-dock")));
  });
  await test("no extra tab or window opened", () => assert.strictEqual(ctx.pages().length, pagesBefore));
  const frame = await (async () => {
    for (let i = 0; i < 40; i++) { const f = ol.frames().find((x) => x.url().includes("report.html")); if (f) return f; await ol.waitForTimeout(250); }
    return null;
  })();
  await test("the results page loads inside the dock", () => assert.ok(frame && /embed=1/.test(frame.url()), frame && frame.url()));
  await test("results show up in the dock", async () => {
    await frame.waitForSelector("#results:not([hidden])", { timeout: 60000 });
    assert.ok((await frame.$$("#tbody tr")).length >= 5);
  });
  await test("the Outlook tab stays the visible tab", async () => assert.strictEqual(await ol.evaluate(() => document.visibilityState), "visible"));
  await test("collapse and expand", async () => {
    const h = () => ol.evaluate(() => document.getElementById("m365-deep-search-dock").shadowRoot.querySelector(".d").getBoundingClientRect().height);
    const full = await h();
    await ol.evaluate(() => document.getElementById("m365-deep-search-dock").shadowRoot.querySelector("[data-a=toggle]").click());
    assert.ok(await h() < 60, "collapsed height " + await h());
    await ol.evaluate(() => document.getElementById("m365-deep-search-dock").shadowRoot.querySelector("[data-a=toggle]").click());
    assert.ok(Math.abs(await h() - full) < 4);
  });
  await test("close removes the dock", async () => {
    await ol.evaluate(() => document.getElementById("m365-deep-search-dock").shadowRoot.querySelector("[data-a=close]").click());
    assert.ok(await ol.evaluate(() => !document.getElementById("m365-deep-search-dock")));
  });
  console.log("page rules that forbid frames");
  csp = "frame-src https://outlook.office.com; child-src https://outlook.office.com";
  await ol.reload();
  await ol.waitForSelector("#m365-deep-search-btn");
  await sw.evaluate((x) => startJob({ raw: "contract", sourceTabId: x, history: false }), olId);
  await test("Chrome lets the extension's own frame through such a rule", async () => {
    await ol.waitForFunction(() => !!document.getElementById("m365-deep-search-dock"), null, { timeout: 15000 });
    const f = await (async () => { for (let i = 0; i < 40; i++) { const x = ol.frames().find((y) => y.url().includes("report.html")); if (x) return x; await ol.waitForTimeout(250); } })();
    await f.waitForSelector("#loading:not([hidden]), #results:not([hidden])", { timeout: 20000 });
  });
  await ol.evaluate(() => document.getElementById("m365-deep-search-dock").shadowRoot.querySelector("[data-a=close]").click());

  console.log("a frame that never answers");
  csp = null;
  await ol.reload();
  await ol.waitForSelector("#m365-deep-search-btn");
  await sw.evaluate(() => chrome.storage.local.set({ dockTimeoutMs: 1 })); // the results page cannot answer in 1 ms
  const opened = ctx.waitForEvent("page", { predicate: (x) => x.url().includes("report.html") && !/embed=1/.test(x.url()), timeout: 30000 }).catch(() => null);
  await sw.evaluate((x) => startJob({ raw: "invoice", sourceTabId: x, history: false }), olId);
  const rp = await opened;
  await test("falls back to a results window", () => assert.ok(rp, "no results page opened"));
  await test("and leaves no dock behind", async () => assert.ok(await ol.evaluate(() => !document.getElementById("m365-deep-search-dock"))));
  await test("no page errors", () => assert.deepStrictEqual(errors, []));

  console.log("\n" + passed + " passed, " + failed + " failed");
  await ctx.close();
  process.exit(failed ? 1 : 0);
})();
