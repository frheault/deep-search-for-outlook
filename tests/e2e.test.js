// End-to-end tests: loads the extension in Chromium and runs it against tests/mock-outlook.html,
// served in place of outlook.office.com. Run: npm run test:e2e   (needs Playwright's Chromium)
// Takes about 8 minutes, because it waits for searches the way a person would.
"use strict";
const path = require("path");
const fs = require("fs");
const os = require("os");
const assert = require("assert");
const { launch } = require("./launch.js");

const EXT = path.resolve(process.env.EXT_DIR || path.join(__dirname, "..", "extension"));
const MOCK = fs.readFileSync(path.join(__dirname, "mock-outlook.html"), "utf8");
const SHOTS = process.env.SHOTS_DIR || path.join(os.tmpdir(), "deep-search-shots");
fs.mkdirSync(SHOTS, { recursive: true });

let passed = 0, failed = 0;
async function test(name, fn) {
  try { await fn(); passed++; console.log("  ok   " + name); }
  catch (e) { failed++; console.log("  FAIL " + name + "\n       " + (e && e.message)); }
}

(async () => {
  const { ctx, sw } = await launch(EXT, "ds-profile-");
  await ctx.route("https://outlook.office.com/**", (r) => r.fulfill({ contentType: "text/html", body: MOCK }));
  // The mock's stand-in for Outlook's search request: answered after 0.7 s, just before its list shows.
  await ctx.route("https://outlook.office.com/searchservice/api/v2/query**", (r) => setTimeout(() => r.fulfill({ contentType: "application/json", body: "{}" }).catch(() => {}), 700));
  const extId = sw.url().split("/")[2];
  await sw.evaluate(() => chrome.storage.sync.set({ historyYears: 3, maxResults: 150 }));
  // Shorter built-in pauses make the run several times faster. FULL_SPEED=1 keeps the real timings (use before a release).
  if (!process.env.FULL_SPEED) await sw.evaluate(() => chrome.storage.local.set({ timeScale: 0.25 }));
  // The mock stops at 40 results per search, so 36 stands in for Outlook's ~1,000 cap.
  await sw.evaluate(() => chrome.storage.local.set({ sliceCapNear: 36 }));
  const errors = [];
  const watch = (p, n) => { p.on("pageerror", (e) => errors.push(n + ": " + e.message)); p.on("console", (m) => { if (m.type() === "error") errors.push(n + ": " + m.text()); }); };

  const ol = await ctx.newPage(); watch(ol, "outlook");
  await ol.goto("https://outlook.office.com/mail/");
  await ol.waitForSelector("#m365-deep-search-btn");
  const olId = await sw.evaluate(async () => (await chrome.tabs.query({ url: "https://outlook.office.com/*" }))[0].id);

  async function closeDock() {
    await ol.evaluate(() => {
      const d = document.getElementById("m365-deep-search-dock");
      if (d && d.shadowRoot) { const b = d.shadowRoot.querySelector("[data-a=close]"); if (b) b.click(); }
    }).catch(() => {});
  }
  async function waitDockFrame(jobId) {
    for (let i = 0; i < 120; i++) {
      const f = ol.frames().find((x) => x.url().includes("report.html") && (!jobId || x.url().includes("job=" + jobId)));
      if (f) return f;
      await ol.waitForTimeout(100);
    }
    throw new Error("dock iframe did not load for job " + jobId);
  }

  async function run(raw, history, opts) {
    opts = opts || {};
    await closeDock();
    const t0 = Date.now();
    const jobId = await sw.evaluate(([r, h, x, f, fo, fz]) => startJob({ raw: r, sourceTabId: x, history: h, force: f, folder: fo, fuzzy: fz }),
      [raw, !!history, olId, !!opts.force, opts.folder || "all", opts.fuzzy !== false]);
    const rp = await waitDockFrame(jobId);
    const first = await rp.waitForSelector("#results:not([hidden]), #error:not([hidden])", { timeout: 60000 }).then(() => Date.now() - t0);
    if (await rp.isVisible("#results")) {
      await rp.waitForFunction(() => document.getElementById("dock").classList.contains("finished"), null, { timeout: 400000 });
      await rp.waitForTimeout(300);
    }
    const foundBy = await rp.$$eval("#cardsView .gn-card", (cards) => cards.reduce((m, c) => {
      const warn = c.querySelector(".pass.warn");
      const scTitle = (c.querySelector(".gn-sc") || {}).title || "";
      const label = warn ? warn.textContent.trim() : ((scTitle.match(/Found by:\s*([^·.]+)/) || [])[1] || "").trim();
      if (label) m[label] = (m[label] || 0) + 1;
      return m;
    }, {}));
    if (process.env.E2E_TIMES) console.log("    [" + raw + (history ? " +older" : "") + ": " + ((Date.now() - t0) / 1000).toFixed(1) + " s]");
    return { rp, jobId, close: closeDock, first, total: Date.now() - t0, foundBy, summary: (await rp.textContent("#summary")) || "", qc: (await rp.textContent("#qcStats")) || "" };
  }
  const n = (summary) => Number((summary.match(/^(\d+)/) || [])[1] || 0);

  console.log("search");
  let r = await run("budget");
  await test("finds results and shows cards within ~6 s", () => { assert.ok(n(r.summary) >= 40, r.summary); assert.ok(r.first < 7000, r.first); });
  await test("collects past the first page of results", () => assert.ok(Object.entries(r.foundBy).filter(([k]) => /^Exact/.test(k)).reduce((a, [, v]) => a + v, 0) >= 40, JSON.stringify(r.foundBy)));
  await test("avatar initials and tags such as Externe never become the sender or subject", async () => {
    const cells = await r.rp.$$eval("#cardsView .gn-card", (t) => t.map((x) => [(x.querySelector(".gn-from") || {}).textContent, (x.querySelector(".subjtext") || {}).textContent]));
    const bad = cells.filter(([f, s]) => /^(BM|NS|MT|Externe|Non lu)$/.test((f || "").trim()) || /^(BM|NS|MT|Externe|Non lu)$/.test((s || "").trim()));
    assert.ok(cells.length > 20 && !bad.length, cells.length + " rows, bad: " + JSON.stringify(bad.slice(0, 3)));
  });
  await test("low-contrast bottom quality-control footer is populated", () => {
    assert.ok(/^\d+ results? found over \d+ search(es)? covering \d+ emails? \(\d+ were cached\) in \d+\.\d+ seconds$/.test(r.qc), r.qc);
  });
  await ol.screenshot({ path: path.join(SHOTS, "1-results-light.png") });

  // Deduplication: submitting identical search reuses finished search in dock without opening extra tabs.
  const pagesBefore = ctx.pages().length;
  await sw.evaluate(([q, x]) => startJob({ raw: q, sourceTabId: x, history: false }), ["budget", olId]);
  await ol.waitForTimeout(400);
  await test("identical search reuses finished results without opening duplicate tabs", () => {
    assert.strictEqual(ctx.pages().length, pagesBefore);
  });

  // Pop-out button opens results in a new tab and closes the dock.
  const popTabP = ctx.waitForEvent("page", { predicate: (x) => x.url().includes("report.html") && !x.url().includes("embed=1"), timeout: 15000 });
  await ol.evaluate(() => document.getElementById("m365-deep-search-dock").shadowRoot.querySelector("[data-a=popout]").click());
  const popTab = await popTabP;
  watch(popTab, "report-tab");
  await popTab.waitForSelector("#results:not([hidden])", { timeout: 15000 });
  await test("pop-out opens results in a standalone tab and removes the dock", async () => {
    assert.ok((await popTab.$$("#cardsView .gn-card")).length > 0);
    assert.ok(await ol.evaluate(() => !document.getElementById("m365-deep-search-dock")));
  });

  // Folder filter client-side on results page (inside Filters popover)
  await popTab.click("#filtersToggle");
  await popTab.selectOption("#folderFilter", "inbox");
  const inboxCount = await popTab.$$eval("#cardsView .gn-card", (t) => t.length);
  await popTab.selectOption("#folderFilter", "user");
  const userCount = await popTab.$$eval("#cardsView .gn-card", (t) => t.length);
  await popTab.selectOption("#folderFilter", "all");
  const allCount = await popTab.$$eval("#cardsView .gn-card", (t) => t.length);
  await popTab.click("#filtersToggle");
  await test("folder filter scopes results to inbox and user-created folders", () => {
    assert.ok(inboxCount > 0 && inboxCount < allCount, `inbox=${inboxCount} all=${allCount}`);
    assert.ok(userCount > 0 && userCount < allCount, `user=${userCount} all=${allCount}`);
  });

  // Dark theme screenshot (standalone tab)
  await sw.evaluate(() => chrome.storage.sync.set({ theme: "dark" }));
  await popTab.waitForTimeout(300);
  await popTab.screenshot({ path: path.join(SHOTS, "4-results-dark.png") });
  await sw.evaluate(() => chrome.storage.sync.set({ theme: "light" }));
  await popTab.waitForTimeout(200);
  await popTab.close();
  await ol.bringToFront();

  // A narrow search that no pass cut short has nothing to split: the date passes are skipped.
  r = await run('+"budget" +"12"', true);
  await test("a narrow search skips the date split and says why", async () => {
    assert.ok(n(r.summary) > 0 && n(r.summary) < 36, r.summary);
    assert.ok(!r.foundBy["Split by date"], JSON.stringify(r.foundBy));
    assert.ok(/not needed/i.test(await r.rp.textContent("#steps")), await r.rp.textContent("#steps"));
  });
  await r.close();

  r = await run("budget", true);
  await test("older mail gets past the per-search limit", () => { assert.ok(r.foundBy["Split by date"] > 0, JSON.stringify(r.foundBy)); assert.ok(n(r.summary) > 80, r.summary); });
  await r.rp.selectOption("#groupBy", "none");
  await r.rp.selectOption("#sortBy", "date:-1");
  const ts = await r.rp.$$eval("#cardsView .gn-card .gn-date", (t) => t.map((x) => Number(x.dataset.ts) || Date.parse(x.title)));
  await test("sorting by date uses real dates", () => assert.ok(ts.length > 0 && ts.every((v, i) => !Number.isNaN(v) && (i === 0 || v <= ts[i - 1]))));
  await r.rp.selectOption("#groupBy", "year");
  await r.rp.selectOption("#sortBy", "date:1");
  const yearsAsc = await r.rp.$$eval("#cardsView details.gn-grp > summary > span:nth-child(2)", (els) => els.map((x) => Number(x.textContent)).filter(Boolean));
  await r.rp.selectOption("#sortBy", "date:-1");
  const yearsDesc = await r.rp.$$eval("#cardsView details.gn-grp > summary > span:nth-child(2)", (els) => els.map((x) => Number(x.textContent)).filter(Boolean));
  const tipYearDate = await r.rp.getAttribute("#sortByWrap", "title");
  await r.rp.selectOption("#groupBy", "band");
  const tipBandDate = await r.rp.getAttribute("#sortByWrap", "title");
  await r.rp.selectOption("#sortBy", "score:-1");
  const tipBandScore = await r.rp.getAttribute("#sortByWrap", "title");
  await test("Sort's tooltip says when it only sorts inside each group", () => {
    assert.ok(/inside each band/.test(tipBandDate), tipBandDate);
    assert.ok(!/inside each/.test(tipBandScore), tipBandScore);
    assert.ok(!/inside each/.test(tipYearDate), tipYearDate);
  });
  await test("grouping cards by year respects oldest-first and newest-first sort", () => {
    assert.ok(yearsAsc.length > 1, `yearsAsc=${JSON.stringify(yearsAsc)}`);
    assert.ok(yearsAsc.every((v, i) => i === 0 || v >= yearsAsc[i - 1]), `yearsAsc=${JSON.stringify(yearsAsc)}`);
    assert.ok(yearsDesc.every((v, i) => i === 0 || v <= yearsDesc[i - 1]), `yearsDesc=${JSON.stringify(yearsDesc)}`);
  });

  r = await run("+budget category:Finance");
  await test("syntax Outlook ignores is retried as plain words, and flagged", async () => {
    assert.ok(/retried as plain words/.test(await r.rp.textContent("#dym")));
    assert.ok(r.foundBy["Plain words"] > 0, JSON.stringify(r.foundBy));
  });
  await test("only cards Outlook filtered by category get the category chip", async () => {
    const cards = await r.rp.$$eval("#cardsView .gn-card", (cs) => cs.map((c) => ({ plain: !!c.querySelector(".pass.warn"), cat: (c.querySelector(".hit.cat") || {}).textContent || "" })));
    assert.ok(cards.length > 0);
    cards.forEach((c) => assert.strictEqual(c.cat, c.plain ? "" : "Finance", JSON.stringify(c)));
  });

  // Outlook said "no results" for the strict step (its plain-word retry is only kept in reserve):
  // the step must read "no results", not "Outlook didn't answer in time".
  r = await run("budgett from:Finance");
  await test("a step Outlook found nothing for says no results, not 'didn't answer'", async () => {
    const job = await sw.evaluate((id) => getJob(id), r.jobId);
    const first = job.passInfo[0];
    assert.ok(first && first.noResults && first.complete === false, JSON.stringify(job.passInfo));
    const steps = await r.rp.textContent("#steps");
    assert.ok(!/didn.t answer/.test(steps), steps);
  });

  // Both steps (exact words, then as typed) find the same one email: once Outlook has answered, a step must not wait out the
  // old fixed 3.5 s for a list that will not change.
  r = await run("62 agenda", false, { fuzzy: false });
  await test("steps that find the same emails end soon after Outlook answers", async () => {
    const job = await sw.evaluate((id) => getJob(id), r.jobId);
    const steps = Object.keys(job.passInfo || {}).length;
    assert.ok(n(r.summary) >= 1 && steps >= 2, r.summary + " / " + steps + " steps");
    // Old code: ~5.5 s per step here (fixed 3.5 s wait); now ~2.9 s, page opening included.
    assert.ok(r.total / steps < 4000, Math.round(r.total / steps) + " ms per step over " + steps + " steps");
  });

  // "Any of your words" mostly adds emails with one word: when the stricter steps found something it isn't
  // run, and the results page offers it instead.
  r = await run("budget attached");
  {
    const job1 = await sw.evaluate((id) => getJob(id), r.jobId);
    const anyI = (job1.passes || []).findIndex((p) => p.id === "any");
    await test("'any of your words' is a suggestion when the other steps found emails", async () => {
      assert.ok(anyI >= 0 && job1.passInfo[anyI] && job1.passInfo[anyI].suggested, JSON.stringify(job1.passInfo));
      assert.ok(await r.rp.isVisible("#anyWordsMsg"), "suggestion button shown");
    });
    const t1 = Date.now();
    await r.rp.click("#anyWordsMsg");
    let job2 = null;
    const prog = [];
    let sweep = false;
    for (let k = 0; k < 600; k++) {
      await new Promise((res) => setTimeout(res, 250));
      // "Any of your words" asked for is its own search (another ID): follow the newest one started.
      job2 = await sw.evaluate(async (t) => {
        const all = await chrome.storage.session.get(null);
        const j = Object.entries(all).filter(([k, v]) => k.startsWith("job:") && v && v.anyWords && v.started >= t).map(([, v]) => v).sort((a, b) => b.started - a.started)[0];
        return j ? getJob(j.id) : null;
      }, t1).catch(() => null);
      if (job2 && job2.started >= t1 && job2.status === "running") {
        prog.push([job2.progress, job2.phase]);
        const curFrame = ol.frames().find((x) => x.url().includes("report.html"));
        if (curFrame && await curFrame.$eval("#fill", (e) => e.classList.contains("working")).catch(() => false)) sweep = true;
      }
      if (job2 && job2.started >= t1 && job2.status !== "running") break;
    }
    await test("the progress bar never goes back and moves during the word checks", () => {
      const p = prog.map((x) => x[0]);
      assert.ok(p.every((x, k) => k === 0 || x >= p[k - 1]), JSON.stringify(p));
      const w = prog.filter((x) => x[1] === "words").map((x) => x[0]);
      assert.ok(!w.length || w[w.length - 1] > w[0] || w.length < 3, "words " + JSON.stringify(w));
    });
    await test("the bar shows time passing while searching, and stops when done", async () => {
      assert.ok(sweep, "sweep seen while running");
      const curFrame = ol.frames().find((x) => x.url().includes("report.html"));
      await curFrame.waitForTimeout(500);
      assert.ok(!(await curFrame.$eval("#fill", (e) => e.classList.contains("working"))), "no sweep when done");
    });
    await test("the suggestion runs 'any of your words' and checks where each word is", () => {
      assert.ok(job2 && job2.status === "done" && job2.anyWords, job2 && job2.status);
      assert.ok(!job2.passInfo[anyI].suggested && job2.passInfo[anyI].scanned > 0, JSON.stringify(job2.passInfo[anyI]));
      // Placed now, or by the search before (nothing is asked twice): no word is left unplaced.
      assert.ok(job2.rows.some((x) => x.places && Object.keys(x.places).length), "some words placed");
      const left = job2.rows.filter((x) => job2.placeChecks.every((c) => !(x.places || {})[c.id]) && !/budget|attach/i.test(x.subject + x.preview));
      assert.deepStrictEqual(left.map((x) => x.subject), []);
    });
    await r.close();
  }

  // Outlook's first search of a session loads its search code first and sends the search only seconds after the
  // click. The extension must wait for it, not press Enter too and send the same search twice.
  // Let the last search finish, restore included: Outlook must be idle when the button appears.
  for (let k = 0, last = -1, same = 0; k < 60 && same < 6; k++) {
    const n2 = await ol.evaluate(() => window.queries.length);
    same = n2 === last ? same + 1 : 0; last = n2;
    await new Promise((res) => setTimeout(res, 400));
  }
  await ol.evaluate(() => window.addSlowSearchButton());
  const qBefore = await ol.evaluate(() => window.queries.length);
  r = await run("70 agenda", false, { fuzzy: false });
  const sent = (await ol.evaluate(() => window.queries)).slice(qBefore);
  await ol.evaluate(() => window.removeSearchButton());
  await test("the first search of a session goes out once", () => {
    assert.ok(n(r.summary) >= 1, r.summary);
    assert.ok(sent.length >= 2 && sent.every((q, i) => i === 0 || q !== sent[i - 1]), "sent twice in a row: " + JSON.stringify(sent));
  });

  r = await run("INV-2024-0457");
  await test("codes are found", async () => assert.ok(/<b>INV-2024-0457<\/b>/.test(await r.rp.$eval("#cardsView .gn-card .subjtext", (e) => e.innerHTML))));
  r = await run("*w65 order");
  await test("text inside words filters the results", async () => {
    assert.ok(/hidden.*without .w65./i.test(r.summary), r.summary);
    assert.ok(/k-part/.test(await r.rp.$eval("#cardsView .gn-card .subjtext", (e) => e.innerHTML)));
  });
  r = await run("*w65");
  await test("inside-word text alone explains itself", async () => assert.ok(/inside words/.test(await r.rp.textContent("#errorText"))));

  console.log("repeat-search cache");
  r = await run("budget review");
  const baseline = n(r.summary);
  await r.close();
  r = await run("budget review", false, { force: false });
  // Reuse finished job or repeat from cache: clear finished job so repeat runs against cache
  await sw.evaluate(async (id) => { await chrome.storage.session.remove(["job:" + id, "rows:" + id]); }, r.jobId);
  await r.close();
  r = await run("budget review");
  await test("a repeat shows earlier results at once", () => assert.ok(r.first < 1500, r.first));
  await test("a repeat finds the same emails, none new", () => {
    assert.strictEqual(n(r.summary), baseline, r.summary);
    assert.ok(!/new/.test(r.summary), r.summary);
  });
  await sw.evaluate(async (id) => { await chrome.storage.session.remove(["job:" + id, "rows:" + id]); }, r.jobId);
  await r.close();
  // The first run stopped a step early (it only repeated earlier emails), so the second ran it to
  // the end; from now on every step is covered and one "anything new?" check answers them all.
  r = await run("budget review");
  await test("a repeat within the hour asks once: nothing new, no step-by-step search", async () => {
    const steps = await r.rp.textContent("#steps");
    assert.ok(/nothing new since your last search/.test(steps), steps);
    assert.strictEqual(n(r.summary), baseline, r.summary);
  });
  await test("Outlook is left showing the remembered emails, not an empty date-limited search", async () => {
    let q = "";
    for (let t = 0; t < 40 && !q.includes("budget"); t++) { await new Promise((res) => setTimeout(res, 250)); q = await ol.$eval("#topSearchInput", (e) => e.value); }
    for (let t = 0; t < 40 && /received>=/.test(q); t++) { await new Promise((res) => setTimeout(res, 250)); q = await ol.$eval("#topSearchInput", (e) => e.value); }
    assert.ok(/budget/.test(q) && !/received>=/.test(q), q);
    let rows = 0;
    for (let t = 0; t < 40 && !rows; t++) { await new Promise((res) => setTimeout(res, 250)); rows = await ol.$$eval("#lb [data-convid]", (e) => e.length); }
    assert.ok(rows > 0, "Outlook's list is empty");
  });
  await sw.evaluate(async (id) => { await chrome.storage.session.remove(["job:" + id, "rows:" + id]); }, r.jobId);
  await r.close();
  await ol.evaluate(() => window.addMail("Budget review: new arrival"));
  r = await run("budget review");
  await test("a new email is marked New", async () => {
    const news = await r.rp.$$eval("#cardsView .gn-card:has(.badge.new) .subjtext", (e) => e.map((x) => x.textContent));
    assert.strictEqual(news.length, 1, JSON.stringify(news));
    assert.ok(/new arrival/.test(news[0]));
  });
  await test("new mail found by the quick check runs the steps as usual", async () => {
    const steps = await r.rp.textContent("#steps");
    assert.ok(!/nothing new since your last search/.test(steps), steps);
  });
  await sw.evaluate(async (id) => { await chrome.storage.session.remove(["job:" + id, "rows:" + id]); }, r.jobId);
  await r.close();
  await sw.evaluate(async () => { const all = await chrome.storage.session.get(null); await chrome.storage.session.remove(Object.keys(all).filter((k) => k.startsWith("r:"))); });
  await ol.evaluate(() => window.addMail("Budget review: second arrival"));
  r = await run("budget review");
  await test("after a restart, new mail is still detected from hashes", async () => {
    const news = await r.rp.$$eval("#cardsView .gn-card:has(.badge.new) .subjtext", (e) => e.map((x) => x.textContent));
    assert.deepStrictEqual(news.map((x) => /second arrival/.test(x)), [true]);
  });
  // The debug logger (present when testing the unpacked source folder, absent from release builds) keeps its own log of search text on purpose, so it is left out of this scan.
  const disk = await sw.evaluate(async () => JSON.stringify(Object.assign(await chrome.storage.local.get(null), { "dsdebug:log": undefined })));
  await test("no email or search text on disk", () => {
    for (const w of ["budget", "review", "Marie", "Finance", "arrival"]) assert.ok(!disk.toLowerCase().includes(w.toLowerCase()), "found " + w);
    // A raw email ID ("C12"). Not lowercased: stored IDs are 12-character codes that may begin "c1".
    assert.ok(!/"C\d{1,4}"/.test(disk), "found a raw email ID: " + (disk.match(/"C\d{1,4}"/) || [])[0]);
  });

  console.log("results page");
  await r.rp.waitForSelector("#cardsView .gn-card", { state: "visible" });
  await test("cards layout renders Outlook-native grouped cards with score rationale tooltip", async () => {
    assert.ok((await r.rp.$$eval("#cardsView .gn-card", (t) => t.length)) > 0);
    const tip = await r.rp.$eval("#cardsView .gn-card .gn-sc", (e) => e.title || "");
    assert.ok(/^Score \d+ \/ 100/.test(tip) && /Found by:/.test(tip), tip);
  });
  await r.rp.selectOption("#groupBy", "folder");
  await test("grouping cards by folder renders collapsible groups", async () => {
    assert.ok((await r.rp.$$eval("#cardsView details.gn-grp", (t) => t.length)) > 0);
  });
  await r.rp.selectOption("#groupBy", "band");
  await r.rp.click("#filtersToggle");
  await r.rp.click("#termChips .term-chip:nth-child(1)");
  await test("clicking a term chip keeps Filters popover open", async () => {
    assert.strictEqual(await r.rp.$eval("#filtersPanel", (el) => el.hidden), false);
  });
  await test("switching words off greys the emails that have no other", async () => {
    // An email has another word when one of its chips is neither off, missing nor unknown.
    const wrong = () => r.rp.$$eval("#cardsView .gn-card", (cs) => cs.filter((c) => c.classList.contains("grey") === !!c.querySelector(".hit:not(.off):not(.miss):not(.notin)")).length);
    assert.strictEqual(await wrong(), 0);
    const chips = await r.rp.$$eval("#termChips .term-chip", (t) => t.length);
    const flip = async () => { for (let i = 2; i <= chips; i++) await r.rp.click(`#termChips .term-chip:nth-child(${i})`); };
    await flip();
    assert.strictEqual(await wrong(), 0);
    assert.ok((await r.rp.$$eval("#cardsView .gn-card.grey", (t) => t.length)) > 0);
    await flip();
  });
  await r.rp.click("#filtersToggle");
  await r.rp.selectOption("#groupBy", "none");
  await r.rp.selectOption("#sortBy", "occ:-1");
  const occ = await r.rp.$$eval("#cardsView .gn-card .gn-sc", (t) => t.map((x) => Number(((x.title || "").match(/·\s*(\d+)\s*total hit/) || [])[1] || 0)));
  await test("sort by most word hits", () => assert.ok(occ.length > 0 && occ.every((v, i) => i === 0 || v <= occ[i - 1]), JSON.stringify(occ.slice(0, 10))));
  const key = await r.rp.$$eval("#cardsView .gn-card", (t) => t[t.length - 1].dataset.key);
  await r.rp.click(`#cardsView .gn-card[data-key="${key}"]`);
  await test("selecting a card opens it in Outlook", async () =>
    assert.ok(await ol.waitForFunction(() => document.getElementById("reading").textContent.startsWith("OPENED"), null, { timeout: 30000 })));

  console.log("popup");
  // Ensure dock is expanded before clicking Save (opening a card collapses it asynchronously).
  await ol.waitForTimeout(400);
  await ol.evaluate(() => {
    const d = document.getElementById("m365-deep-search-dock");
    if (d && d.shadowRoot && d.shadowRoot.querySelector(".d.min")) {
      d.shadowRoot.querySelector("[data-a=toggle]").click();
    }
  });
  await r.rp.click("#save");
  await r.rp.waitForSelector('#save[aria-pressed="true"]', { timeout: 5000 });
  const diskAfterSave = await sw.evaluate(async () => JSON.stringify(Object.assign(await chrome.storage.local.get(null), { "dsdebug:log": undefined })));
  await test("no plaintext email, history, or saved search text on disk", () => {
    for (const w of ["budget", "review", "Marie", "Finance", "arrival"]) {
      assert.ok(!diskAfterSave.toLowerCase().includes(w.toLowerCase()), "found " + w);
    }
    assert.ok(!/"C\d{1,4}"/.test(diskAfterSave), "found a raw email ID: " + (diskAfterSave.match(/"C\d{1,4}"/) || [])[0]);
  });
  const ol2 = await ctx.newPage(); await ol2.goto("https://outlook.office.com/mail/shared.finance@acme.com/inbox");
  const pop = await ctx.newPage(); watch(pop, "popup"); await pop.setViewportSize({ width: 440, height: 700 });
  await pop.goto(`chrome-extension://${extId}/popup.html`); await pop.waitForTimeout(500);
  await test("mailbox picker lists the shared mailbox", async () =>
    assert.ok((await pop.$$eval("#mailbox option", (o) => o.map((x) => x.textContent))).some((t) => /shared\.finance@acme\.com/.test(t))));
  await test("form explains AND/OR in tooltips (no label hints) and live-filtered history", async () => {
    const html = await pop.innerHTML("#adv");
    assert.ok(!html.includes("dsf-op\">(AND)") && !html.includes("(AND→OR)"), "operator hints should be gone from labels");
    const tip = await pop.getAttribute('#adv input[id^="dsf-must-"]', "title");
    assert.ok(/Spaces, commas and AND/.test(tip) && /OR for either/.test(tip), "tooltip should explain AND/OR: " + tip);
    await pop.fill('#adv input[id^="dsf-must-"]', "review");
    await pop.waitForTimeout(200);
    const items = await pop.$$eval("#adv .dsf-recent-fill", (els) => els.map((e) => e.textContent));
    assert.ok(items.some((t) => /budget review/i.test(t)), JSON.stringify(items));
  });
  await pop.click("#tab-saved"); await pop.waitForTimeout(300);
  await test("saved and recent searches", async () => {
    assert.deepStrictEqual(await pop.$$eval("#savedList .q-text", (e) => e.map((x) => x.textContent)), ["budget review"]);
    assert.ok((await pop.$$eval("#recentList .q-text", (e) => e.length)) > 0);
  });

  // Capture Outlook advanced-search panel and search tips screenshots
  await ol.setViewportSize({ width: 1280, height: 800 });
  await ol.bringToFront();
  await closeDock();
  await ol.click("#m365-deep-search-menu");
  await ol.waitForTimeout(300);
  await ol.screenshot({ path: path.join(SHOTS, "3-advanced-search-in-outlook.png") });
  await ol.evaluate(() => {
    const sh = document.getElementById("m365-deep-search-panel").shadowRoot;
    sh.querySelector(".dsh-btn").click();
  });
  await ol.waitForTimeout(250);
  await ol.screenshot({ path: path.join(SHOTS, "5-search-tips.png") });

  await test("no page errors", () => assert.deepStrictEqual(errors, []));

  await ctx.close();
  console.log("\n" + passed + " passed, " + failed + " failed   (screenshots in " + SHOTS + ")");
  process.exit(failed ? 1 : 0);
})().catch((e) => { console.error(e); process.exit(1); });
