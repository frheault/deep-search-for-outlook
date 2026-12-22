// Is a word in the email's body, or only in its attachment? In a real browser, against the mock Outlook.
// Run: npm run test:places
"use strict";
const path = require("path");
const fs = require("fs");
const assert = require("assert");
const { launch } = require("./launch.js");
const EXT = path.resolve(process.env.EXT_DIR || path.join(__dirname, "..", "extension"));
const MOCK = fs.readFileSync(path.join(__dirname, "mock-outlook.html"), "utf8");
let passed = 0, failed = 0;
async function test(name, fn) {
  try { await fn(); passed++; console.log("  ok   " + name); } catch (e) { failed++; console.log("  FAIL " + name + "\n       " + (e && e.message)); }
}

(async () => {
  const { ctx, sw } = await launch(EXT, "ds-places-");
  await ctx.route("https://outlook.office.com/**", (r) => r.fulfill({ contentType: "text/html", body: MOCK }));
  await ctx.route("https://outlook.office.com/searchservice/api/v2/query**", (r) => setTimeout(() => r.fulfill({ contentType: "application/json", body: "{}" }).catch(() => {}), 700));
  await sw.evaluate(() => chrome.storage.local.set({ timeScale: 0.25 }));
  const ol = await ctx.newPage();
  await ol.goto("https://outlook.office.com/mail/");
  await ol.waitForSelector("#m365-deep-search-btn");
  await ol.evaluate(() => window.addPlaced([
    { s: "Zephyr plan" }, { s: "Minutes", b: "the zephyr went well" }, { s: "Agenda", a: "zephyr slides" },
    { s: "Report", b: "about zephyr", a: "zephyr annex" }, { s: "Notes", p: "zephyr first", b: "" }, { s: "Quokka zephyr" },
    { s: "Quokka list", a: "zephyr table" },
    { s: "Vortex plan" }, { s: "Quill minutes", b: "vortex details" }, { s: "Quill deck", a: "vortex slides" }, { s: "Quill gnomon", a: "sundial" },
    { s: "Wombat paper", c: "zephyr inside the file" }, { s: "Wombat memo", b: "in the text: zephyr|positioning", c: "figures" }, { s: "Wombat unread", c: "zephyr too", u: true }]));
  const olId = await sw.evaluate(async () => (await chrome.tabs.query({ url: "https://outlook.office.com/*" }))[0].id);
  const run = async (raw, opts) => {
    const from = await ol.evaluate(() => { window.opened = []; return window.queries.length; });
    const jobId = await sw.evaluate(([r, x, o]) => startJob(Object.assign({ raw: r, sourceTabId: x, force: true }, o)), [raw, olId, opts || {}]);
    let job;
    for (let i = 0; i < 240; i++) { job = await sw.evaluate((id) => getJob(id), jobId); if (job.status !== "running") break; await ol.waitForTimeout(250); }
    assert.strictEqual(job.status, "done", job.error);
    const f = ol.frames().find((x) => x.url().includes("job=" + jobId));
    await f.waitForFunction(() => document.getElementById("dock").classList.contains("finished"));
    await f.waitForTimeout(300);
    const cards = () => f.$$eval("#cardsView .gn-card", (cs) => Object.fromEntries(cs.map((c) => [c.querySelector(".gn-subj, .gn-r2, .gn-mid").textContent, {
      at: [...c.querySelectorAll(".hit-at")].map((x) => x.textContent), why: c.querySelector(".gn-sc").title, score: Number(c.querySelector(".gn-sc").textContent) }])));
    const at = Object.fromEntries(job.rows.map((r) => [r.subject, r.places || {}]));
    const opened = await ol.evaluate(() => window.opened);
    return { job, f, cards, at, opened, asked: (await ol.evaluate((n) => window.queries.slice(n), from)).filter((q) => /body:|attachment:/.test(q)) };
  };
  const find = (cards, subject) => (Object.entries(cards).find(([k]) => k.includes(subject)) || [])[1];

  let r = await run('+"zephyr"', { fuzzy: false });
  await test("body, attachment only, and both are told apart", () => {
    const got = Object.fromEntries(Object.entries(r.at).map(([s, p]) => [s, p['"zephyr"'] || "shown"]));
    assert.deepStrictEqual(got, { "Zephyr plan": "shown", Minutes: "body", Agenda: "attachment", Report: "body", Notes: "shown", "Quokka zephyr": "shown", "Quokka list": "attachment",
      "Wombat paper": "file", "Wombat memo": "body", "Wombat unread": "unsure" });
  });
  await test("emails with the word only in an attachment are left out until asked for", async () => {
    let c = await r.cards();
    assert.ok(!find(c, "Agenda") && find(c, "Minutes") && find(c, "Report"), Object.keys(c).join(" | "));
    await r.f.evaluate(() => document.getElementById("includeAttach").click());
    await r.f.waitForTimeout(300);
    c = await r.cards();
    assert.ok(find(c, "Agenda"), Object.keys(c).join(" | "));
    assert.deepStrictEqual([find(c, "Agenda").at, find(c, "Minutes").at, find(c, "Zephyr plan").at, find(c, "Notes").at].map(String), ["attachment name", "body", "subject", "preview"]);
    assert.ok(/Only in an attachment.s name/.test(find(c, "Agenda").why) && /In the body, below the preview/.test(find(c, "Minutes").why), find(c, "Minutes").why);
    assert.ok(find(c, "Minutes").score > find(c, "Agenda").score);
  });
  await test("few searches, and only the unclear emails are opened, never unread ones", () => {
    assert.ok(r.asked.length <= 5, r.asked.join("\n"));
    assert.deepStrictEqual(r.opened.sort(), ["Report", "Wombat memo", "Wombat paper"]);
  });
  await test("words only inside an attached file: left out like the others, and said so", async () => {
    const c = await r.cards();
    assert.deepStrictEqual(find(c, "Wombat paper").at, ["in attached file"]);
    assert.ok(/Only inside an attached file/.test(find(c, "Wombat paper").why) && /unread/.test(find(c, "Wombat unread").why), find(c, "Wombat unread").why);
  });
  await sw.evaluate(() => chrome.storage.sync.set({ readUnclear: false }));
  r = await run('+"zephyr"', { fuzzy: false });
  await test("without reading: nothing is opened, and the doubt is said", async () => {
    assert.deepStrictEqual(r.opened, []);
    assert.deepStrictEqual(["Report", "Wombat memo", "Wombat paper"].map((s) => r.at[s]['"zephyr"']), ["unsure", "unsure", "unsure"]);
    assert.ok(find(await r.cards(), "Wombat paper"), "never left out on a doubt");
  });
  await sw.evaluate(() => chrome.storage.sync.remove("readUnclear"));
  r = await run('+"zephyr" +"quokka"', { fuzzy: false });
  await test("nothing is asked for words that show", () => {
    assert.ok(r.asked.every((q) => !/body:"quokka"/.test(q) || /subject:/.test(q)), r.asked.join("\n"));
    assert.strictEqual(r.at["Quokka list"]['"zephyr"'], "attachment");
    assert.deepStrictEqual(r.opened, [], "no doubt, nothing opened");
  });
  await test("a word that is only in attachment names, nowhere in a body: still told", async () => {
    r = await run('+"sundial"', { fuzzy: false });
    assert.deepStrictEqual(r.at["Quill gnomon"], { '"sundial"': "attachment" }, r.asked.join("\n"));
  });
  await test("Look in the body, alternatives: each word looked for", async () => {
    r = await run("+(body:vortex OR body:sundial)", { fuzzy: false });
    assert.strictEqual(r.at["Quill minutes"].vortex, "body", JSON.stringify(r.at));
    assert.deepStrictEqual(find(await r.cards(), "Quill minutes").at, ["body"]);
  });
  await test("no reading pane beside the list: back to the list after each email", async () => {
    await ol.evaluate(() => { window.noPane = true; window.backs = 0; });
    r = await run('+"zephyr"', { fuzzy: false });
    assert.deepStrictEqual(["Report", "Wombat memo", "Wombat paper"].map((s) => r.at[s]['"zephyr"']), ["body", "body", "file"]);
    assert.strictEqual(await ol.evaluate(() => window.backs), 3);
    // The main search is then run once more, to leave its list in Outlook.
    await ol.waitForFunction(() => document.querySelectorAll("#lb [role=option]").length > 0, null, { timeout: 10000 });
  });
  await test("Stop while emails are opened: no more opened, nothing guessed, the emails kept", async () => {
    await ol.evaluate(() => { window.opened = []; });
    const id = await sw.evaluate((x) => startJob({ raw: '+"zephyr"', sourceTabId: x, force: true, fuzzy: false }), olId);
    await ol.waitForFunction(() => window.opened.length > 0, null, { timeout: 60000, polling: 20 });
    await ol.click("#m365-deep-search-banner button");
    await ol.waitForTimeout(3000);
    const job = await sw.evaluate((i) => getJob(i), id), at = (s) => (job.rows.find((x) => x.subject === s).places || {})['"zephyr"'];
    assert.deepStrictEqual([job.status, job.stoppedByUser, job.rows.length], ["done", true, r.job.rows.length]);
    assert.deepStrictEqual(["Report", "Wombat memo", "Wombat paper"].map(at), ["unsure", "unsure", "unsure"]);
    assert.ok(await ol.evaluate(() => window.opened.length) <= 2);
    assert.ok(await ol.evaluate(() => document.querySelectorAll("#lb [role=option]").length) > 0, "the list is back");
    await ol.evaluate(() => { window.noPane = false; });
  });
  // An Outlook that answers body: searches with "nothing found": no email may be called attachment-only for it.
  await ol.evaluate(() => { const k = window.kql; window.kql = (q) => (/attachment:/.test(q) ? k(q) : () => false); });
  r = await run('+"zephyr"', { fuzzy: false });
  await test("a wrong empty answer from Outlook never hides an email", async () => {
    assert.ok(Object.values(r.at).every((p) => !p['"zephyr"']), JSON.stringify(r.at));
    assert.ok(find(await r.cards(), "Agenda"));
  });
  await test("the same when no email shows the word in its text", async () => {
    r = await run('+"vortex"', { fuzzy: false });
    assert.ok(Object.values(r.at).every((p) => !p['"vortex"']), JSON.stringify(r.at));
    const c = await r.cards();
    assert.ok(find(c, "Quill deck") && find(c, "Quill minutes").score > 50);
  });
  await test("opened in one folder: Outlook is set to all folders before any search, or the page says it isn't", async () => {
    const setup = (all) => ol.evaluate((all) => {
      document.querySelectorAll("#searchScopeButtonId, #mockMenu").forEach((x) => x.remove());
      const b = document.createElement("button"), m = document.createElement("div");
      b.id = "searchScopeButtonId"; b.textContent = "Sent Items\ue70d"; m.id = "mockMenu"; m.hidden = true;
      b.onclick = () => { m.hidden = false; m.replaceChildren(...[all, "Current folder"].map((t) => { const x = document.createElement("div"); x.setAttribute("role", "menuitemradio"); x.textContent = t; x.onclick = () => { b.textContent = t + "\ue70d"; m.replaceChildren(); }; return x; })); };
      document.getElementById("topSearchInput").after(b, m);
      window.scopes = [];
      window.queries.push = function (q) { window.scopes.push(b.textContent); return Array.prototype.push.call(this, q); };
    }, all);
    const note = (r) => r.f.evaluate(() => /searched only/.test(document.body.innerText));
    await setup("All folders");
    r = await run('+"vortex"', { fuzzy: false });
    const scopes = await ol.evaluate(() => window.scopes);
    assert.ok(scopes.length > 1 && scopes.every((x) => x.startsWith("All folders")), scopes.join());
    assert.ok(!r.job.searchedIn && !(await note(r)));
    // The selector drawn only once a search has started: that search is run again, in all folders.
    await setup("All folders");
    await ol.evaluate(() => {
      const b = document.getElementById("searchScopeButtonId"), box = document.getElementById("topSearchInput"), push = window.queries.push;
      b.remove();
      window.queries.push = function (q) { if (!b.isConnected) box.after(b); return push.call(this, q); };
    });
    r = await run('+"vortex"', { fuzzy: false });
    const late = await ol.evaluate(() => window.scopes);
    assert.ok(late.length > 2 && late.slice(1).every((x) => x.startsWith("All folders")), late.join());
    await setup("Something else");
    r = await run('+"vortex"', { fuzzy: false });
    assert.strictEqual(r.job.searchedIn, "Sent Items");
    assert.ok(await note(r));
  });
  await ctx.close();
  console.log("\n" + passed + " passed, " + failed + " failed");
  process.exit(failed ? 1 : 0);
})().catch((e) => { console.error(e); process.exit(1); });
