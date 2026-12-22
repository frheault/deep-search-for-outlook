// Store screenshots and promo tiles, made by running the real extension against scene.html, a
// stand-in webmail page filled with invented people and emails. No real mailbox is involved.
// Run: node scripts/store-shots/shoot.js [outDir]   (npm run build first is not needed: it loads extension/)
// Writes raw-*.png; copy them to docs/screenshots and docs/promo under their store names.
// Captures at the store size (1280x800). The results panel is an extension frame inside the page;
// at a 2x scale factor Chromium paints it at the wrong width in screenshots, so 1x is used.
"use strict";
const path = require("path");
const fs = require("fs");
const os = require("os");
const { chromium } = require("playwright");

const ROOT = path.join(__dirname, "..", "..");
const EXT = path.resolve(process.env.EXT_DIR || path.join(ROOT, "extension"));
const SCENE = fs.readFileSync(path.join(__dirname, "scene.html"), "utf8");
const OUT = path.resolve(process.argv[2] || path.join(os.tmpdir(), "ds-store-shots"));
fs.mkdirSync(OUT, { recursive: true });
const wait = (ms) => new Promise((r) => setTimeout(r, ms));

(async () => {
  const ctx = await chromium.launchPersistentContext(fs.mkdtempSync(path.join(os.tmpdir(), "ds-shots-")), {
    channel: process.env.CHROME_BIN ? undefined : "chromium",
    executablePath: process.env.CHROME_BIN || undefined,
    headless: !process.env.HEADED,
    viewport: { width: 1280, height: 800 },
    deviceScaleFactor: Number(process.env.DSF || 1),
    colorScheme: "light",
    locale: "en-US",
    ignoreDefaultArgs: ["--disable-extensions"],
    args: ["--disable-dev-shm-usage", `--disable-extensions-except=${EXT}`, `--load-extension=${EXT}`]
  });
  const swP = ctx.serviceWorkers()[0] ? null : ctx.waitForEvent("serviceworker", { timeout: 60000 });
  await ctx.route("https://outlook.office.com/**", (r) => r.fulfill({ contentType: "text/html", body: SCENE }));
  const sw = ctx.serviceWorkers()[0] || await swP;
  await sw.evaluate(() => chrome.storage.local.set({ dockHeight: 600 }));
  const extId = new URL(sw.url()).host;

  const ol = await ctx.newPage();
  for (const p of ctx.pages()) if (p !== ol) await p.close().catch(() => {});
  const tabId = () => sw.evaluate(async () => (await chrome.tabs.query({ url: "https://outlook.office.com/*" }))[0].id);
  const open = async (theme) => {
    await ol.goto("https://outlook.office.com/mail/?theme=" + theme);
    await ol.waitForSelector("#m365-deep-search-btn");
    await ol.mouse.move(1270, 790);
  };
  const job = (id) => sw.evaluate(async (i) => (await chrome.storage.session.get("job:" + i))["job:" + i], id);
  const untilDone = async (id) => { for (let n = 0; n < 400; n++) { const j = await job(id); if (j && j.status !== "running") return j; await wait(500); } throw new Error("search did not finish"); };
  const dockFrame = async () => { for (let i = 0; i < 80; i++) { const f = ol.frames().find((x) => x.url().includes("report.html")); if (f) return f; await wait(250); } throw new Error("no dock"); };
  const shot = (name, page) => (page || ol).screenshot({ path: path.join(OUT, name) });
  const closeDock = () => ol.evaluate(() => { const d = document.getElementById("m365-deep-search-dock"); if (d) d.shadowRoot.querySelector("[data-a=close]").click(); });

  // 1. Results docked in the mail page, dark.
  await open("dark");
  const id1 = await sw.evaluate((t) => startJob({ raw: "budget forecast", sourceTabId: t, history: false, force: true }), await tabId());
  await untilDone(id1);
  let f = await dockFrame();
  await f.waitForSelector("#results:not([hidden])");
  await f.evaluate(() => { if (!document.getElementById("attachOnlyWrap").hidden) document.getElementById("includeAttach").click(); });
  await wait(2500);
  await f.evaluate(() => { document.activeElement && document.activeElement.blur(); });
  await shot("raw-1-results-dark.png");
  console.log("1 done", (await job(id1)).count, "emails");

  // 2. The advanced form over the mail page, dark.
  await closeDock();
  await wait(500);
  await ol.click("#m365-deep-search-menu");
  await wait(600);
  await ol.evaluate(() => {
    const root = document.getElementById("m365-deep-search-panel").shadowRoot;
    const set = (name, v) => { const i = root.querySelector('input[id^="dsf-' + name + '-"]'); if (i) { i.value = v; i.dispatchEvent(new Event("input", { bubbles: true })); } };
    set("must", "budget forecast");
    set("from", "priya, marie");
    set("attachName", ".xlsx");
    const more = root.querySelector("details:not([open]) > summary, .dsf-more-toggle");
    if (more) more.click();
  });
  await wait(600);
  // The Deep search button in view: the panel scrolls when More options are open.
  await ol.evaluate(() => { const r = document.getElementById("m365-deep-search-panel").shadowRoot; r.querySelectorAll("*").forEach((e) => { if (e.scrollHeight > e.clientHeight + 5 && /auto|scroll/.test(getComputedStyle(e).overflowY)) e.scrollTop = 9999; }); document.getElementById("m365-deep-search-panel").scrollTop = 9999; });
  await wait(200);
  await shot("raw-2-form-dark.png");
  await ol.keyboard.press("Escape");

  // 3. A search running, light: banner, steps and first results in the dock.
  await open("light");
  const id3 = await sw.evaluate((t) => startJob({ raw: "budjet forcast", sourceTabId: t, history: false, force: true }), await tabId());
  f = await dockFrame();
  for (let n = 0; n < 600; n++) {
    const j = await job(id3);
    const rows = await f.$$("#cardsView .gn-card[data-key]").catch(() => []);
    if (j && j.status === "running" && rows.length >= 4) break;
    if (j && j.status !== "running") break;
    await wait(150);
  }
  await wait(300);
  await shot("raw-3-searching-light.png");
  await untilDone(id3);

  // 4. The first search's results in their own tab, light, with "Has attachment" ticked: shows
  //    words found inside attachments.
  await wait(1500);
  const rp = await ctx.newPage();
  await rp.goto(`chrome-extension://${extId}/report.html?job=${id1}`);
  await rp.waitForSelector("#results:not([hidden])");
  await rp.click("#filtersToggle");
  await rp.click("#flag_attachment");
  await rp.evaluate(() => { const b = document.getElementById("includeAttach"); if (!b.checked) b.click(); });
  await rp.click("#filtersToggle");
  await wait(1500);
  await shot("raw-4-results-light.png", rp);
  await rp.close();

  // 5. Search tips next to the form, light.
  await closeDock();
  await ol.bringToFront();
  await wait(400);
  await ol.click("#m365-deep-search-menu");
  await wait(600);
  await ol.evaluate(() => {
    const b = document.getElementById("m365-deep-search-panel").shadowRoot.querySelector(".dsh-btn");
    if (b) b.click();
  });
  await wait(800);
  await shot("raw-5-tips-light.png");

  // Promo tiles: rendered from promo.html with the hero screenshot.
  const icon = "data:image/png;base64," + fs.readFileSync(path.join(EXT, "icons", "icon128.png")).toString("base64");
  const hero = "data:image/png;base64," + fs.readFileSync(path.join(OUT, "raw-1-results-dark.png")).toString("base64");
  const html = fs.readFileSync(path.join(__dirname, "promo.html"), "utf8").replace(/__ICON__/g, icon).replace(/__HERO__/g, hero);
  for (const [w, h, name] of [[1400, 560, "marquee-promo-tile-1400x560.png"], [440, 280, "small-promo-tile-440x280.png"]]) {
    const promo = await ctx.newPage(); // a fresh page per tile (reusing one left the small tile blank)
    await promo.setViewportSize({ width: w, height: h });
    await promo.setContent(html.replace("__SIZE__", w > 500 ? "big" : "small"));
    await wait(400);
    await promo.screenshot({ path: path.join(OUT, "raw-" + name) });
    await promo.close();
  }
  await ctx.close();
  console.log("raw captures in " + OUT);
})().catch((e) => { console.error(e); process.exit(1); });
