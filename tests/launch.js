// Starts Chromium with the extension loaded and returns { ctx, sw } (sw: its background worker).
// The worker sometimes never shows up on a slow machine (CI): opening one of the extension's own pages
// wakes it, and if that isn't enough the browser is started again, before any test has run.
"use strict";
const crypto = require("crypto");
const fs = require("fs");
const os = require("os");
const path = require("path");
const { chromium } = require("playwright");

// Chromium names an unpacked extension after its folder's path.
function extensionId(dir) {
  const hex = crypto.createHash("sha256").update(fs.realpathSync(dir)).digest("hex").slice(0, 32);
  return [...hex].map((h) => String.fromCharCode(97 + parseInt(h, 16))).join("");
}

async function findWorker(ctx, ext) {
  const mine = (w) => /^chrome-extension:\/\/[a-p]{32}\/background\.js$/.test(w.url());
  const until = async (ms) => {
    const end = Date.now() + ms;
    while (Date.now() < end) {
      const sw = ctx.serviceWorkers().find(mine);
      if (sw) return sw;
      await new Promise((r) => setTimeout(r, 200));
    }
    return null;
  };
  const sw = await until(10000);
  if (sw) return sw;
  const page = await ctx.newPage();
  await page.goto("chrome-extension://" + extensionId(ext) + "/options.html").catch(() => {});
  const woken = await until(15000);
  await page.close().catch(() => {});
  return woken;
}

async function launch(ext, profilePrefix) {
  const chromeBin = process.env.CHROME_BIN || undefined;
  const args = ["--disable-dev-shm-usage", `--disable-extensions-except=${ext}`, `--load-extension=${ext}`];
  if (process.env.CI) args.unshift("--no-sandbox");
  for (let attempt = 1; attempt <= 3; attempt++) {
    const profile = fs.mkdtempSync(path.join(os.tmpdir(), profilePrefix));
    const ctx = await chromium.launchPersistentContext(profile, {
      channel: chromeBin ? undefined : "chromium",
      headless: !process.env.HEADED,
      viewport: { width: 1280, height: 800 },
      executablePath: chromeBin,
      ignoreDefaultArgs: ["--disable-extensions"],
      args
    });
    ctx.on("close", () => { try { fs.rmSync(profile, { recursive: true, force: true, maxRetries: 3 }); } catch (e) { /* still in use */ } });
    const sw = await findWorker(ctx, ext);
    if (sw) return { ctx, sw };
    console.log("  (the extension did not start, attempt " + attempt + " of 3, browser: " + (chromeBin || "Playwright's Chromium") + ")");
    await ctx.close();
  }
  throw new Error("The extension's background worker never started." +
    (chromeBin ? " CHROME_BIN must be Chromium: Google Chrome ignores --load-extension." : ""));
}

module.exports = { launch, extensionId };
