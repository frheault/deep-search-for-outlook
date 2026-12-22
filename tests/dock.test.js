// Bottom-dock test: the results page appears as a panel inside the (mock) Outlook tab, no extra
// tab or window opens, and the panel can be collapsed and closed. Run: npm run test:dock
"use strict";
const path = require("path");
const fs = require("fs");
const assert = require("assert");
const { launch } = require("./launch.js");

const EXT = path.resolve(process.env.EXT_DIR || path.join(__dirname, "..", "extension"));
const MOCK = fs.readFileSync(path.join(__dirname, "mock-outlook.html"), "utf8");
let passed = 0, failed = 0;
async function test(name, fn) {
  try { await fn(); passed++; console.log("  ok   " + name); }
  catch (e) { failed++; console.log("  FAIL " + name + "\n       " + (e && e.message)); }
}

(async () => {
  const { ctx, sw } = await launch(EXT, "ds-dock-");
  let csp = null; // a page rule that forbids framing anything but Outlook itself
  await ctx.route("https://outlook.office.com/**", (r) => r.fulfill({ contentType: "text/html", body: MOCK, headers: csp ? { "Content-Security-Policy": csp } : {} }));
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
    assert.ok((await frame.$$("#cardsView .gn-card[data-key]")).length >= 5);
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
  await test("a smaller window keeps the panel's buttons and the form's Search button in reach", async () => {
    await ol.waitForFunction(() => !document.getElementById("m365-deep-search-dim"), null, { timeout: 60000 }); // the search is over
    const box = (sel) => ol.evaluate((sel) => { const r = document.getElementById("m365-deep-search-dock").shadowRoot.querySelector(sel).getBoundingClientRect(); return { top: r.top, bottom: r.bottom }; }, sel);
    const click = (a) => ol.evaluate((a) => document.getElementById("m365-deep-search-dock").shadowRoot.querySelector("[data-a=" + a + "]").click(), a);
    await click("grow");
    await ol.setViewportSize({ width: 900, height: 420 });
    const close = await box("[data-a=close]");
    assert.ok(close.top >= 0 && close.bottom <= 420, JSON.stringify(close));
    await ol.click("#m365-deep-search-btn");
    const form = () => ol.evaluate(() => {
      const root = Array.from(document.querySelectorAll("*")).map((e) => e.shadowRoot).find((r) => r && r.querySelector(".p"));
      return root.querySelector(".p").getBoundingClientRect().bottom;
    });
    assert.ok(await form() <= (await box(".d")).top, "form ends at " + await form());
    await ol.setViewportSize({ width: 700, height: 360 });
    await ol.waitForTimeout(500);
    assert.ok(await form() <= (await box(".d")).top, "after resizing, form ends at " + await form());
    // A search that ends asks for its panel to open again: not over the form in use.
    await frame.evaluate(() => parent.postMessage({ dsDock: true, type: "expand" }, "*"));
    await ol.waitForTimeout(300);
    assert.ok(await form() <= (await box(".d")).top, "the panel stays closed under the open form");
    await ol.click("#m365-deep-search-btn");
    await ol.setViewportSize({ width: 1280, height: 800 });
    await click("toggle");
    await click("grow");
  });
  await test("close removes the dock", async () => {
    await ol.evaluate(() => document.getElementById("m365-deep-search-dock").shadowRoot.querySelector("[data-a=close]").click());
    assert.ok(await ol.evaluate(() => !document.getElementById("m365-deep-search-dock")));
  });
  console.log("a new search cancels the running one");
  await ol.evaluate(() => document.getElementById("m365-deep-search-dock") && document.getElementById("m365-deep-search-dock").remove());
  const ids = await sw.evaluate(async (x) => {
    const a = await startJob({ raw: "project", sourceTabId: x, history: false, force: true });
    await new Promise((r) => setTimeout(r, 1500)); // let it get going
    const b = await startJob({ raw: "budget", sourceTabId: x, history: false, force: true });
    return [a, b];
  }, olId);
  const jobOf = (id) => sw.evaluate(async (i) => (await chrome.storage.session.get("job:" + i))["job:" + i], id);
  await test("the first search is cancelled", async () => {
    const a = await jobOf(ids[0]);
    assert.ok(a.cancelled && a.status === "error", JSON.stringify({ s: a.status, c: a.cancelled }));
  });
  await test("the second search finishes normally", async () => {
    await sw.evaluate(async (i) => { for (let n = 0; n < 240; n++) { const j = (await chrome.storage.session.get("job:" + i))["job:" + i]; if (j && j.status !== "running") return; await new Promise((r) => setTimeout(r, 500)); } }, ids[1]);
    const b = await jobOf(ids[1]);
    assert.strictEqual(b.status, "done");
    assert.ok(b.count > 0);
  });
  await test("the cancelled search stays cancelled (late progress ignored)", async () => assert.strictEqual((await jobOf(ids[0])).status, "error"));
  await ol.evaluate(() => document.getElementById("m365-deep-search-dock") && document.getElementById("m365-deep-search-dock").remove());

  console.log("closing the dock stops its search");
  const sid = await sw.evaluate(async (x) => {
    const id = await startJob({ raw: "project", sourceTabId: x, history: false, force: true });
    await new Promise((r) => setTimeout(r, 1500));
    return id;
  }, olId);
  await test("the search is running behind the open dock", async () => {
    assert.strictEqual((await jobOf(sid)).status, "running");
    assert.ok(await ol.evaluate(() => !!document.getElementById("m365-deep-search-dock")));
  });
  await ol.evaluate(() => document.getElementById("m365-deep-search-dock").shadowRoot.querySelector("[data-a=close]").click());
  await new Promise((r) => setTimeout(r, 1200));
  await test("closing the dock cancels that search", async () => {
    const j = await jobOf(sid);
    assert.ok(j.cancelled && j.status === "error", JSON.stringify({ s: j.status, c: j.cancelled }));
  });
  await test("Outlook's banner is gone too", async () => assert.ok(await ol.evaluate(() => !document.getElementById("m365-deep-search-banner"))));
  await test("closing a finished search's dock leaves it alone", async () => {
    const j = await jobOf(ids[1]);
    assert.strictEqual(j.status, "done");
  });

  console.log("Stop in the banner really stops");
  await sw.evaluate(() => self.DSCache.clear()); // no remembered results: the search must scroll the list, not stop early
  const stopId = await sw.evaluate(async (x) => {
    const id = await startJob({ raw: "budget", sourceTabId: x, history: false, force: true });
    await new Promise((r) => setTimeout(r, 1500));
    return id;
  }, olId);
  // Click Stop just after the banner first shows emails found, i.e. while the results list is being scrolled.
  const clicked = await ol.evaluate(() => new Promise((resolve) => {
    let n = 0;
    const iv = setInterval(() => {
      const b = document.querySelector("#m365-deep-search-banner");
      if (!b) { if (++n > 400) { clearInterval(iv); resolve(false); } return; }
      const t = b.querySelector(".m365ds-btext").textContent;
      if (/[1-9]\d* found/.test(t)) { clearInterval(iv); setTimeout(() => { window.__dimTop = (document.elementFromPoint(200, 300) || {}).id; const x = document.querySelector("#m365-deep-search-banner .m365ds-stop"); if (x) x.click(); resolve(true); }, 60); }
    }, 20);
  }));
  await test("Stop was clicked while the search was in flight", () => assert.ok(clicked));
  await test("the Outlook page is greyed (and covered, so clicks can't reach it) while searching", async () => assert.strictEqual(await ol.evaluate(() => window.__dimTop), "m365-deep-search-dim"));
  await test("the grey layer is gone after Stop", async () => assert.ok(await ol.evaluate(() => !document.getElementById("m365-deep-search-dim"))));
  await new Promise((r) => setTimeout(r, 6000)); // longer than a scroll step still in flight
  await test("the banner stays gone after Stop", async () => assert.ok(await ol.evaluate(() => !document.getElementById("m365-deep-search-banner"))));
  await test("the search is recorded as stopped", async () => { const j = await jobOf(stopId); assert.ok(j.status === "done" && j.stoppedByUser, JSON.stringify({ s: j.status, st: j.stoppedByUser })); });
  await ol.evaluate(() => document.getElementById("m365-deep-search-dock") && document.getElementById("m365-deep-search-dock").shadowRoot.querySelector("[data-a=close]").click());

  console.log("form filters arrive ticked on the results page");
  // A fresh page: the mock still lists the previous "budget" results, and a search whose list does not change is skipped as "never scrape the folder".
  await ol.reload();
  await ol.waitForSelector("#m365-deep-search-btn");
  await sw.evaluate((x) => startJob({ raw: "budget", sourceTabId: x, history: false, force: true, form: { must: "budget", attachments: true, flagged: true } }), olId);
  const ff = await (async () => { for (let i = 0; i < 60; i++) { const x = ol.frames().find((y) => y.url().includes("report.html")); if (x) return x; await ol.waitForTimeout(250); } })();
  await ff.waitForSelector("#results:not([hidden]), #error:not([hidden])", { timeout: 30000 });
  await ff.waitForFunction(() => document.getElementById("cardsView") && document.getElementById("flagbar") && !document.getElementById("flagbar").hidden, null, { timeout: 30000 }).catch(() => {});
  await test("Has attachment and Flagged are ticked for you, Unread and Important are not", async () => {
    const st = await ff.evaluate(() => ["attachment", "unread", "flagged", "important"].map((k) => document.getElementById("flag_" + k).checked));
    assert.deepStrictEqual(st, [true, false, true, false]);
  });
  await test("the search itself was not limited to emails with attachments", async () => {
    const raw = await sw.evaluate(async () => { const all = await chrome.storage.session.get(null); const j = Object.entries(all).filter(([k]) => k.startsWith("job:")).map(([, v]) => v).sort((a, b) => b.started - a.started)[0]; return j.raw; });
    assert.ok(!/hasattachments|isflagged/.test(raw), raw);
  });
  // The same words again with other filters: the finished search is reused, with this time's filters ticked.
  await sw.evaluate(async () => {
    for (let i = 0; i < 240; i++) {
      const all = await chrome.storage.session.get(null);
      const j = Object.entries(all).filter(([k]) => k.startsWith("job:")).map(([, v]) => v).sort((a, b) => b.started - a.started)[0];
      if (j && j.status !== "running") return;
      await new Promise((r) => setTimeout(r, 500));
    }
  });
  const reused = await sw.evaluate((x) => startJob({ raw: "budget", sourceTabId: x, history: false, form: { must: "budget", unread: true } }), olId);
  await ol.waitForTimeout(1500);
  const rf2 = ol.frames().filter((y) => y.url().includes("report.html")).pop();
  await rf2.waitForSelector("#results:not([hidden])", { timeout: 20000 });
  await test("reusing a finished search ticks the filters chosen this time", async () => {
    await rf2.waitForFunction(() => document.getElementById("flag_unread").checked, null, { timeout: 10000 }).catch(() => {});
    const st = await rf2.evaluate(() => ["attachment", "unread", "flagged", "important"].map((k) => document.getElementById("flag_" + k).checked));
    assert.deepStrictEqual(st, [false, true, false, false], "job " + reused);
  });
  await ol.evaluate(() => document.getElementById("m365-deep-search-dock") && document.getElementById("m365-deep-search-dock").shadowRoot.querySelector("[data-a=close]").click());

  console.log("emails open only after the search");
  const early = await sw.evaluate(async (x) => {
    const id = await startJob({ raw: "invoice", sourceTabId: x, history: false, force: true });
    await new Promise((r) => setTimeout(r, 800));
    const j = (await chrome.storage.session.get("job:" + id))["job:" + id];
    const res = await openResult({ jobId: id, key: ((j.rows || [])[0] || { key: "x" }).key });
    return { status: j.status, res };
  }, olId);
  await test("opening an email while searching is refused", () => assert.ok(early.status !== "running" || (early.res && early.res.ok === false), JSON.stringify(early)));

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
  // A new window starts at about:blank, so look for it by polling rather than on the "page" event.
  const opened = (async () => {
    for (let i = 0; i < 120; i++) {
      const f = ctx.pages().find((x) => x.url().includes("report.html") && !/embed=1/.test(x.url()));
      if (f) return f;
      await new Promise((r) => setTimeout(r, 250));
    }
    return null;
  })();
  await sw.evaluate((x) => startJob({ raw: "invoice", sourceTabId: x, history: false }), olId);
  const rp = await opened;
  await test("falls back to a results tab", async () => {
    const info = rp ? "" : JSON.stringify({ pages: ctx.pages().map((x) => x.url()), jobs: await sw.evaluate(async () => Object.values(await chrome.storage.session.get(null)).filter((j) => j && j.raw).map((j) => [j.raw, j.status, j.cancelled, j.error, j.dock])) });
    assert.ok(rp, "no results page opened " + info);
  });
  await test("and leaves no dock behind", async () => assert.ok(await ol.evaluate(() => !document.getElementById("m365-deep-search-dock"))));
  await test("no page errors", () => assert.deepStrictEqual(errors, []));

  console.log("\n" + passed + " passed, " + failed + " failed");
  await ctx.close();
  process.exit(failed ? 1 : 0);
})();
