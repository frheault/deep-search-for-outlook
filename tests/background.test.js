// The real background worker (background.js, cache.js...) under a fake browser and clock: which results
// are reused, between days and between accounts. Run: npm test
"use strict";
const path = require("path");
const fs = require("fs");
const vm = require("vm");
const assert = require("assert");
const EXT = path.resolve(process.env.EXT_DIR || path.join(__dirname, "..", "extension"));

function world() {
  const w = { now: new Date(2026, 11, 21, 15).getTime(), collects: [], reads: [],
    tab: { id: 1, windowId: 1, index: 0, url: "https://outlook.office.com/mail/" }, tabs: null, address: "jane@one.example", pageId: "load1" };
  class FakeDate extends Date { constructor(...a) { if (a.length) super(...a); else super(w.now); } static now() { return w.now; } }
  const area = (name) => {
    const m = {};
    return {
      async get(k) { const o = k == null ? m : Object.fromEntries([].concat(k).filter((x) => x in m).map((x) => [x, m[x]])); w.reads.push(name + ":" + (k == null ? "*" : [].concat(k).join())); return structuredClone(o); },
      async set(o) { Object.assign(m, structuredClone(o)); },
      async remove(k) { [].concat(k).forEach((x) => delete m[x]); }
    };
  };
  const ev = { addListener() {} };
  let onMessage = null;
  const tabs = () => w.tabs || [w.tab];
  const chrome = {
    runtime: { id: "x", getURL: (p) => "chrome-extension://x/" + p, onInstalled: ev, onMessage: { addListener(f) { onMessage = f; } } },
    contextMenus: { onClicked: ev }, action: {}, windows: { async update() {} },
    storage: { session: area("session"), local: area("local"), sync: area("sync") },
    tabs: { onRemoved: ev, async get() { return w.tab; }, async query(q) { return /chrome-extension/.test(String(q.url)) ? [] : tabs(); },
      async update() { return w.tab; }, async create() { return w.tab; },
      async sendMessage(id, m) {
        if (m.type === "ping" && w.onPing) w.onPing();
        if (m.type === "ping") return { ok: true, hasSearch: true, hasRows: true, address: w.address, pageId: w.pageId, addressPending: false };
        if (m.type === "collect") w.collects.push(m);
        return { ok: true };
      } }
  };
  const c = vm.createContext({ chrome, console, setTimeout, clearTimeout, setInterval, clearInterval, crypto, TextEncoder, TextDecoder, btoa, atob, URL, Date: FakeDate });
  c.self = c;
  for (const f of ["dict", "shared", "linguistics", "outlook-parse", "query", "score", "cache", "background"]) {
    vm.runInContext(fs.readFileSync(path.join(EXT, f + ".js"), "utf8"), c, { filename: f + ".js" });
  }
  const send = (m, s) => new Promise((r) => onMessage(m, s || { id: "x", tab: w.tab, frameId: 0, url: w.tab.url }, r));
  w.send = send;
  w.drop = (id) => chrome.storage.session.remove(["job:" + id, "rows:" + id]); // as after five newer searches
  w.progress = (jobId, patch) => send({ type: "jobProgress", jobId, patch });
  w.job = async (jobId) => (await send({ type: "getJob", jobId }, { id: "x", url: "chrome-extension://x/report.html" })).job;
  // Starts a search; if Outlook is asked, answers every step with `mail` (subjects). Returns what is shown.
  w.search = async (query, mail, opts) => {
    const before = w.collects.length;
    const { jobId } = await send(Object.assign({ type: "startJob", query, sourceTabId: 1 }, opts));
    for (let i = 0; i < 100 && w.collects.length === before && (await w.job(jobId)).status === "running"; i++) await new Promise((r) => setTimeout(r, 10));
    const asked = w.collects.length > before;
    if (asked) {
      const rows = mail.map((s) => Object.assign({ key: s, from: "Bob", subject: s, preview: "", ts: w.now, pass: 0 }, typeof s === "object" ? s : null));
      const passes = w.collects[w.collects.length - 1].passes;
      for (let i = 0; i < passes.length; i++) await w.progress(jobId, { newRows: i ? [] : rows, passDone: { i, keys: rows.map((r) => r.key), scanned: mail.length, complete: true, newest: w.now } });
      if (w.beforeDone) await w.beforeDone(jobId);
      await w.progress(jobId, { status: "done", phase: "done", finished: w.now });
    }
    const job = await w.job(jobId);
    return { jobId, asked, status: job.status, error: job.error, shown: job.rows.map((r) => r.subject) };
  };
  return w;
}

let passed = 0, failed = 0;
async function test(name, fn) {
  try { await fn(); passed++; console.log("  ok   " + name); }
  catch (e) { failed++; console.log("  FAIL " + name + "\n       " + (e && e.stack || e)); }
}
const DAY = 864e5;

(async () => {
  console.log("background worker");
  await test("received:today never shows yesterday's results, reused or remembered", async () => {
    const w = world();
    assert.deepStrictEqual((await w.search("budget received:today", ["monday"])).shown, ["monday"]);
    assert.strictEqual((await w.search("budget received:today", [])).asked, false); // same day: shown again
    w.now += DAY;
    const next = await w.search("budget received:today", ["tuesday"]);
    assert.strictEqual(next.asked, true);
    assert.deepStrictEqual(next.shown, ["tuesday"]);
  });
  await test("two accounts never share results, even at the same Outlook address", async () => {
    const w = world();
    await w.search("salary", ["private to one"]);
    w.address = "jane@two.example"; w.pageId = "load2";
    const two = await w.search("salary", []);
    assert.strictEqual(two.asked, true);
    assert.deepStrictEqual(two.shown, []);
    w.address = "JANE@one.example"; w.pageId = "load3";
    const back = await w.search("salary", []);
    assert.strictEqual(back.asked, false);
    assert.deepStrictEqual(back.shown, ["private to one"]);
  });
  await test("address unknown: results are reused within the page load only", async () => {
    const w = world();
    w.address = "";
    await w.search("salary", ["first load"]);
    assert.strictEqual((await w.search("salary", [])).asked, false);
    w.pageId = "load2";
    const other = await w.search("salary", []);
    assert.strictEqual(other.asked, true);
    assert.deepStrictEqual(other.shown, []);
  });
  await test("a tab reloaded as an account that can't be read stops the search; nothing is mixed", async () => {
    const w = world();
    let pings = 0;
    w.onPing = () => { if (++pings === 2) { w.address = ""; w.pageId = "load2"; } }; // right after the search was started
    const r = await w.search("salary", ["mail of account B"]);
    assert.strictEqual(r.status, "error");
    assert.ok(/another account/.test(r.error), r.error);
    w.onPing = null; w.address = "jane@one.example"; w.pageId = "load3";
    const back = await w.search("salary", ["mine"]);
    assert.strictEqual(back.asked, true);
    assert.deepStrictEqual(back.shown, ["mine"]);
  });
  await test("an address that shows up during the search doesn't stop it", async () => {
    const w = world();
    let pings = 0;
    w.address = "";
    w.onPing = () => { if (++pings === 2) w.address = "jane@one.example"; };
    assert.deepStrictEqual((await w.search("salary", ["a"])).shown, ["a"]);
  });
  await test("received:today that ends after midnight belongs to the day it was started", async () => {
    const w = world();
    w.now = new Date(2026, 11, 21, 23, 59, 50).getTime();
    const p = w.search("budget received:today", ["monday"]);
    while (!w.collects.length) await new Promise((res) => setTimeout(res, 5));
    w.now += 60000;
    await p;
    assert.deepStrictEqual((await w.search("budget received:today", ["tuesday"])).shown, ["tuesday"]);
  });
  await test("the account's address is never stored, only a hash", async () => {
    const w = world();
    const r = await w.search("salary", ["a"]);
    const job = await w.job(r.jobId);
    assert.ok(/#a:/.test(job.mailbox) && !/jane|example/i.test(job.mailbox), job.mailbox);
  });
  await test("a progress update doesn't read the search's emails, and none are lost", async () => {
    const w = world();
    const r = await w.search("budget", ["a", "b", "c"], { force: true });
    const id = r.jobId;
    const again = await w.search("budget", ["a", "b"], { force: true });
    assert.deepStrictEqual(again.shown, ["a", "b"]);
    // A running search: tick, add emails, tick.
    const before = w.collects.length;
    w.search("other words", ["x"], { force: true });
    for (let i = 0; i < 100 && w.collects.length === before; i++) await new Promise((res) => setTimeout(res, 10));
    const live = w.collects[w.collects.length - 1].jobId;
    await new Promise((res) => setTimeout(res, 100));
    w.reads.length = 0;
    await w.progress(id, { progress: 50 });
    assert.ok(!w.reads.some((x) => x.includes("rows:")), w.reads.join(" "));
    assert.deepStrictEqual((await w.job(live)).rows.map((x) => x.subject), ["x"]);
    assert.strictEqual((await w.job(live)).count, 1);
  });
  await test("a word is only asked for where it doesn't show, and never twice for the same email", async () => {
    const w = world(), asked = [];
    w.beforeDone = async (jobId) => {
      const needs = await w.send({ type: "placeNeeds", jobId });
      asked.push(needs.words.map((x) => x.id + ": " + x.need.map((n) => n.key + (n.strict ? "!" : "")).join()));
      await w.progress(jobId, { placeDone: { id: "git", body: ["minutes"], attachment: ["agenda"], none: [], unknown: 0, searches: 2 } });
      if (asked.length === 1) assert.strictEqual((await w.send({ type: "placeNeeds", jobId })).words.length, 0);
    };
    const mail = ["git notes", "minutes", "agenda"], at = (job) => job.rows.map((r) => (r.places || {}).git || "").join();
    const a = await w.job((await w.search("+git", mail)).jobId);
    assert.deepStrictEqual([asked[0], at(a), a.places.git.body, a.places.git.attachment], [["git: minutes!,agenda!"], ",body,attachment", 1, 1]);
    w.beforeDone = async (jobId) => asked.push((await w.send({ type: "placeNeeds", jobId })).words.map((x) => x.id));
    const b = await w.job((await w.search("+git zephyr", mail)).jobId);
    assert.deepStrictEqual([asked[1], at(b)], [["zephyr"], ",body,attachment"], "the earlier answers are kept with the emails");
    await w.search("+git quokka", mail, { force: true });
    assert.ok(asked[2].includes("git"), "Refresh asks again");
  });
  await test("the step without quotes: its emails stay in the question about where the words are", async () => {
    const w = world();
    let needs;
    w.beforeDone = async (jobId) => { needs = await w.send({ type: "placeNeeds", jobId }); };
    await w.search('+report +"bradipho"', [{ key: "u", subject: "report", pass: 1 }, { key: "f", subject: "summaries", preview: "bradipho", pass: 2 }], { force: true });
    assert.ok(/bradipho/.test(needs.scope) && !/"bradipho"/.test(needs.scope), needs.scope);
  });
  await test("a new reply: where the words were is asked again", async () => {
    const w = world(), asked = [];
    w.beforeDone = async (jobId) => {
      asked.push((await w.send({ type: "placeNeeds", jobId })).words.map((x) => x.id).join());
      await w.progress(jobId, { placeDone: { id: "zephyr", body: ["c"], unknown: 0, searches: 1 } });
    };
    for (const m of [{ preview: "old" }, { preview: "old" }, { preview: "new", ts: 1e12 + 1000 }]) { await w.drop((await w.search("+git zephyr", [Object.assign({ key: "c", subject: "git", ts: 1e12 }, m)])).jobId); w.now += DAY; }
    assert.deepStrictEqual(asked, ["zephyr", "", "zephyr"]);
  });
  await test("one email known by its conversation, then by conversation and date, stays one", async () => {
    const w = world(), ts = w.now - DAY;
    await w.drop((await w.search("budget report", [{ key: "A", subject: "one", ts }])).jobId);
    w.now += DAY;
    const job = await w.job((await w.search("budget report", [{ key: "A|" + ts, subject: "one", ts }, { key: "A|5", subject: "two", ts: ts - 5 }])).jobId);
    assert.deepStrictEqual(job.rows.map((r) => [r.subject, !!r.isNew]), [["one", false], ["two", false]]);
  });
  await test("where the words are is asked without the exclusions, which differ from step to step", async () => {
    const w = world();
    let needs;
    w.beforeDone = async (jobId) => { needs = await w.send({ type: "placeNeeds", jobId }); };
    await w.search("+zephyr from:marie -cv", ["one", "two"], { force: true });
    assert.ok(/zephyr/.test(needs.scope) && /from:marie/.test(needs.scope) && !/NOT|cv/.test(needs.scope), needs.scope);
  });
  console.log("\n" + passed + " passed, " + failed + " failed");
  process.exit(failed ? 1 : 0);
})();
