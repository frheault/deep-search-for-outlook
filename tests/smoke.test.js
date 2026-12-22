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

  await test("Outlook rows: unread, flagged and attachment come from the row's states, not its words", async () => {
    const p = await ctx.newPage();
    const load = async () => {
      await p.setContent("<body></body>");
      await p.evaluate(() => { window.chrome = { runtime: { sendMessage() {} }, storage: {} }; });
      for (const f of ["shared", "icons", "theme", "linguistics", "outlook-parse", "query", "outlook-dom"]) await p.addScriptTag({ path: path.join(extDir, f + ".js") });
    };
    await load();
    const read = (label, lines) => p.evaluate(([label, lines]) => {
      const row = window.DSShared.el("div", { role: "option", "aria-label": label }, lines.map((t) => window.DSShared.el("div", { text: t })));
      document.body.replaceChildren(window.DSShared.el("div", { role: "listbox" }, [row]));
      const r = window.DSOutlookDom.extractRow(row);
      return [r.unread, r.flagged, r.attachment].map(Number).join("");
    }, [label, lines]);
    const L = ["Marie Tremblay", "Sujet", "10:42", "Bonjour"];
    assert.strictEqual(await read("Marie Tremblay Organisme \u00e0 but non lucratif 10:42", ["Marie Tremblay", "Organisme \u00e0 but non lucratif", "10:42"]), "000");
    assert.strictEqual(await read("Marie Tremblay Payment flagged, unread notice 10:42 with attachments, indicateur", L), "000");
    assert.strictEqual(await read("Unread Collapsed Has attachments Flagged Marie Tremblay Sujet 10:42", L), "111");
    assert.strictEqual(await read("Non lu R\u00e9duit Contient des pi\u00e8ces jointes Avec indicateur Marie Tremblay Sujet", L), "111");
    assert.strictEqual(await read("Unread Flagged Someone Else unread", L), "110"); // sender written differently
    assert.strictEqual(await read("Someone Else flagged unread", L), "000");
    assert.strictEqual(await read("Alex Morgan Payment flagged for Bob 10:42", ["Bob", "Payment flagged for Bob", "10:42"]), "000"); // sent items
    assert.strictEqual(await read("Selected Non lus Someone Else flagged", L), "100");
    assert.strictEqual(await p.evaluate(() => {
      document.body.innerHTML = '<div id="primaryMailboxRoot_1"><span>Jane.Doe@Example.com</span><span>12</span></div>';
      return window.DSOutlookDom.myAddress();
    }), "jane.doe@example.com", "without the unread count");
    // Lists not grouped by conversation: several emails share a conversation ID and none is lost.
    const keysOf = (rows) => p.evaluate((rows) => {
      const el = window.DSShared.el;
      document.body.replaceChildren(el("div", { role: "listbox" }, rows.map(([label, conv, date], i) =>
        el("div", { role: "option", "aria-label": label, "data-convid": conv, id: "r" + Math.random() }, [el("span", { title: date, text: "x" + i })]))));
      return window.DSOutlookDom.findRows().map(window.DSOutlookDom.rowKey);
    }, rows);
    const one = ["Marie Hi", "A", "2025-03-04 10:12"], two = ["Bob Re Hi", "A", "2025-03-05 09:00"], other = ["Eve Yo", "B", "2025-03-01 08:00"];
    assert.deepStrictEqual(await keysOf([one, other]), ["A", "B"]);
    // The messages of an open conversation, also once its header is scrolled away.
    for (const label of ["Unread Has attachments Expanded Marie Hi", "Non lu Contient des pi\u00e8ces jointes D\u00e9velopp\u00e9e Marie Hi"]) {
      assert.deepStrictEqual(await keysOf([[label, "A", one[2]], two, one]), ["A", "A", "A"], label);
    }
    assert.deepStrictEqual(await keysOf([two, one]), ["A", "A"]);
    // Another list (page loaded again), its two emails never on screen together.
    await p.reload(); await load();
    assert.deepStrictEqual(await keysOf([one, other]), ["A", "B"]);
    const far = await keysOf([other, two]);
    assert.ok(/^A\|\d+$/.test(far[1]), far.join(" "));
    assert.deepStrictEqual(await keysOf([["Jane Doe Expanded access", "C", "2025-03-01 08:00"], two, one]), ["C|" + new Date(2025, 2, 1, 8).getTime(), far[1], "A"]);
    // "Searching..." is not "no results", though Outlook shows both in the same place.
    const empty = (msg) => p.evaluate((msg) => {
      document.body.innerHTML = '<div id="MailList"><div>R\u00e9sultats</div><div id="EmptyState_MainMessage"></div></div>';
      document.getElementById("EmptyState_MainMessage").textContent = msg;
      return window.DSOutlookDom.noResultsShown();
    }, msg);
    assert.deepStrictEqual([await empty("Recherche en cours..."), await empty("Searching\u2026"), await empty("Aucun r\u00e9sultat"), await empty("We didn't find anything.")], [false, false, true, true]);
    await p.evaluate(() => { const e = document.createElement("div"); e.id = "primaryMailboxRoot_1"; e.title = "Jane.Doe@Example.com"; document.body.append(e); });
    assert.strictEqual(await p.evaluate(() => window.DSOutlookDom.myAddress()), "jane.doe@example.com");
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
